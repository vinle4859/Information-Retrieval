"""
From-scratch Boolean Inverted Index with shunting-yard Boolean query parser.

Supports explicit AND, OR, NOT operators, parentheses, and implicit AND for
multi-term queries, returning matching document IDs ordered by term-hit count.
"""

from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from typing import Sequence

from .ingestion import UnifiedDocument
from .preprocessing import TextPreprocessor

QUERY_LEXER_RE = re.compile(r"\(|\)|\bAND\b|\bOR\b|\bNOT\b|[a-zA-Z0-9]+-[a-zA-Z0-9]+|[a-zA-Z0-9]+")


@dataclass
class Posting:
    """Single postings entry storing document index and term frequency."""

    doc_idx: int
    tf: int


class BooleanInvertedIndex:
    """Inverted index supporting exact Boolean set algebra (AND / OR / NOT)."""

    def __init__(self, preprocessor: TextPreprocessor | None = None) -> None:
        self.preprocessor = preprocessor or TextPreprocessor()
        self.postings: dict[str, list[Posting]] = defaultdict(list)
        self.doc_ids: list[str] = []
        self.all_doc_indices: set[int] = set()
        self.total_tokens: int = 0

    def build(self, documents: Sequence[UnifiedDocument]) -> None:
        """Construct the inverted index from a sequence of UnifiedDocuments."""
        self.postings.clear()
        self.doc_ids = [d.doc_id for d in documents]
        self.all_doc_indices = set(range(len(documents)))
        self.total_tokens = 0

        for doc_idx, doc in enumerate(documents):
            tokens = self.preprocessor.process(doc.searchable_text)
            self.total_tokens += len(tokens)
            for tok, tf in Counter(tokens).items():
                self.postings[tok].append(Posting(doc_idx=doc_idx, tf=tf))

    def get_stats(self) -> dict[str, float | int]:
        """Return vocabulary size, total postings, and average postings length."""
        vocab_size = len(self.postings)
        total_postings = sum(len(plist) for plist in self.postings.values())
        avg_postings = round(total_postings / vocab_size, 2) if vocab_size else 0.0
        return {
            "num_documents": len(self.doc_ids),
            "vocabulary_size": vocab_size,
            "total_postings": total_postings,
            "avg_postings_length": avg_postings,
            "total_indexed_tokens": self.total_tokens,
        }

    def _tokenize_boolean_query(self, query: str) -> list[str]:
        """Lex query into operators, parentheses, and stemmed terms with implicit AND."""
        raw_tokens = QUERY_LEXER_RE.findall(query)
        out: list[str] = []
        prev_is_operand_or_rparen = False

        for raw in raw_tokens:
            if raw in ("AND", "OR"):
                # Guard against dangling binary operators (e.g. after stopword removal)
                if prev_is_operand_or_rparen:
                    out.append(raw)
                    prev_is_operand_or_rparen = False
            elif raw == "NOT":
                if prev_is_operand_or_rparen:
                    out.append("AND")
                out.append("NOT")
                prev_is_operand_or_rparen = False
            elif raw == "(":
                if prev_is_operand_or_rparen:
                    out.append("AND")
                out.append("(")
                prev_is_operand_or_rparen = False
            elif raw == ")":
                while out and out[-1] in ("AND", "OR", "NOT"):
                    out.pop()
                if out and out[-1] == "(":
                    out.pop()
                    prev_is_operand_or_rparen = bool(out and out[-1] not in ("AND", "OR", "NOT", "("))
                else:
                    out.append(")")
                    prev_is_operand_or_rparen = True
            else:
                norm_list = self.preprocessor.process(raw)
                if not norm_list:
                    continue
                for term in norm_list:
                    if prev_is_operand_or_rparen:
                        out.append("AND")
                    out.append(term)
                    prev_is_operand_or_rparen = True

        while out and out[-1] in ("AND", "OR", "NOT"):
            out.pop()
        return out

    def _to_rpn(self, tokens: list[str]) -> list[str]:
        """Convert infix Boolean expression to Reverse Polish Notation."""
        precedence = {"NOT": 3, "AND": 2, "OR": 1}
        output: list[str] = []
        ops: list[str] = []

        for tok in tokens:
            if tok == "(":
                ops.append(tok)
            elif tok == ")":
                while ops and ops[-1] != "(":
                    output.append(ops.pop())
                if ops and ops[-1] == "(":
                    ops.pop()
            elif tok in precedence:
                while ops and ops[-1] != "(" and (
                    precedence[ops[-1]] > precedence[tok]
                    or (precedence[ops[-1]] == precedence[tok] and tok != "NOT")
                ):
                    output.append(ops.pop())
                ops.append(tok)
            else:
                output.append(tok)

        while ops:
            if ops[-1] not in ("(", ")"):
                output.append(ops.pop())
            else:
                ops.pop()
        return output

    def search(self, query: str, top_k: int = 10, fallback_or: bool = True) -> list[tuple[str, float]]:
        """
        Evaluate a Boolean query and return [(doc_id, score), ...].

        If explicit AND returns 0 results on a natural-language query without explicit operators
        and fallback_or is True, falls back to OR matching scored by matched-term overlap.
        """
        tokens = self._tokenize_boolean_query(query)
        if not tokens:
            return []

        has_explicit_ops = any(t in ("AND", "OR", "NOT", "(", ")") for t in QUERY_LEXER_RE.findall(query))
        rpn = self._to_rpn(tokens)
        stack: list[set[int]] = []
        query_terms: list[str] = []

        for tok in rpn:
            if tok == "NOT":
                a = stack.pop() if stack else set()
                stack.append(self.all_doc_indices - a)
            elif tok == "AND":
                b = stack.pop() if stack else set()
                a = stack.pop() if stack else set()
                stack.append(a & b)
            elif tok == "OR":
                b = stack.pop() if stack else set()
                a = stack.pop() if stack else set()
                stack.append(a | b)
            else:
                query_terms.append(tok)
                matched = {p.doc_idx for p in self.postings.get(tok, [])}
                stack.append(matched)

        result_indices = stack[-1] if stack else set()
        if not result_indices and fallback_or and not has_explicit_ops and query_terms:
            for t in query_terms:
                result_indices |= {p.doc_idx for p in self.postings.get(t, [])}

        # Score matching docs by term-hit count in O(postings) rather than O(N^2)
        term_set = set(query_terms)
        doc_hits: Counter[int] = Counter()
        for t in term_set:
            for p in self.postings.get(t, []):
                if p.doc_idx in result_indices:
                    doc_hits[p.doc_idx] += 1
        scored: list[tuple[str, float]] = [
            (self.doc_ids[idx], float(doc_hits[idx]) if doc_hits[idx] > 0 else 1.0)
            for idx in result_indices
        ]

        scored.sort(key=lambda x: (-x[1], x[0]))
        return scored[:top_k]
