"""
Lexical ranking engines for SmartEdU:
1. TFIDFEngine: Vector Space Model with sublinear TF-IDF (unigrams + bigrams) and cosine similarity.
2. BM25Engine: From-scratch Okapi BM25 with field boosting (title 2.0x, metadata 1.5x, body 1.0x).
"""

from __future__ import annotations

import math
from collections import Counter, defaultdict
from typing import Sequence

import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from .ingestion import UnifiedDocument
from .preprocessing import TextPreprocessor


class TFIDFEngine:
    """Vector Space Model using scikit-learn TF-IDF (1,2)-grams and cosine similarity."""

    def __init__(self, preprocessor: TextPreprocessor | None = None) -> None:
        self.preprocessor = preprocessor or TextPreprocessor()
        self.vectorizer = TfidfVectorizer(
            ngram_range=(1, 2),
            sublinear_tf=True,
            lowercase=False,
        )
        self.doc_ids: list[str] = []
        self.tfidf_matrix = None

    def build(self, documents: Sequence[UnifiedDocument]) -> None:
        """Fit TF-IDF vectorizer and transform all documents."""
        self.doc_ids = [d.doc_id for d in documents]
        corpus_strings = [self.preprocessor.process_to_string(d.searchable_text) for d in documents]
        self.tfidf_matrix = self.vectorizer.fit_transform(corpus_strings)

    def search(self, query: str, top_k: int = 10) -> list[tuple[str, float]]:
        """Rank documents by cosine similarity to the preprocessed query vector."""
        if self.tfidf_matrix is None or not self.doc_ids:
            return []
        q_str = self.preprocessor.process_to_string(query)
        if not q_str.strip():
            return []
        q_vec = self.vectorizer.transform([q_str])
        sims = cosine_similarity(q_vec, self.tfidf_matrix).ravel()
        top_indices = np.argsort(-sims)
        results: list[tuple[str, float]] = []
        for idx in top_indices:
            score = float(sims[idx])
            if score <= 0.0:
                break
            results.append((self.doc_ids[idx], round(score, 6)))
            if len(results) >= top_k:
                break
        return results


class BM25Engine:
    """
    From-scratch Okapi BM25 ranker with field-weighted term frequencies.

    Field weights:
    - Title: 2.0x
    - Metadata / Identifiers (doc_id, student_id, course_code, department, standing): 1.5x
    - Body: 1.0x
    """

    def __init__(
        self,
        k1: float = 1.5,
        b: float = 0.75,
        preprocessor: TextPreprocessor | None = None,
    ) -> None:
        self.k1 = k1
        self.b = b
        self.preprocessor = preprocessor or TextPreprocessor()
        self.doc_ids: list[str] = []
        self.doc_freqs: dict[str, int] = defaultdict(int)
        self.idf: dict[str, float] = {}
        self.doc_term_freqs: list[dict[str, float]] = []
        self.doc_lengths: list[float] = []
        self.avg_dl: float = 0.0
        self.n_docs: int = 0

    def build(self, documents: Sequence[UnifiedDocument]) -> None:
        """Index documents and precompute BM25 IDF weights and field-boosted term frequencies."""
        self.doc_ids = [d.doc_id for d in documents]
        self.n_docs = len(documents)
        self.doc_freqs.clear()
        self.idf.clear()
        self.doc_term_freqs = []
        self.doc_lengths = []

        for doc in documents:
            title_tokens = self.preprocessor.process(doc.title)
            meta_str = " ".join(
                str(v)
                for v in (
                    doc.doc_id,
                    doc.linked_student_id or "",
                    doc.linked_course_code or "",
                    doc.metadata.get("department", ""),
                    doc.metadata.get("standing", ""),
                    doc.metadata.get("term", ""),
                    doc.doc_type,
                )
                if v
            )
            meta_tokens = self.preprocessor.process(meta_str)
            body_tokens = self.preprocessor.process(doc.body)

            tf_map: dict[str, float] = defaultdict(float)
            for t in title_tokens:
                tf_map[t] += 2.0
            for t in meta_tokens:
                tf_map[t] += 1.5
            for t in body_tokens:
                tf_map[t] += 1.0

            doc_len = sum(tf_map.values())
            self.doc_term_freqs.append(dict(tf_map))
            self.doc_lengths.append(doc_len)
            for term in tf_map:
                self.doc_freqs[term] += 1

        self.avg_dl = sum(self.doc_lengths) / self.n_docs if self.n_docs else 1.0
        for term, df in self.doc_freqs.items():
            self.idf[term] = math.log((self.n_docs - df + 0.5) / (df + 0.5) + 1.0)

    def search_with_terms(
        self, query: str, top_k: int = 10
    ) -> list[tuple[str, float, dict[str, float]]]:
        """Return [(doc_id, bm25_score, {term: contribution}), ...] sorted descending."""
        if not self.n_docs:
            return []
        q_tokens = self.preprocessor.process(query)
        if not q_tokens:
            return []
        q_counts = Counter(q_tokens)

        scored: list[tuple[str, float, dict[str, float]]] = []
        for idx in range(self.n_docs):
            tf_map = self.doc_term_freqs[idx]
            dl = self.doc_lengths[idx]
            norm_factor = self.k1 * (1.0 - self.b + self.b * (dl / self.avg_dl))
            total_score = 0.0
            term_contribs: dict[str, float] = {}

            for term, qtf in q_counts.items():
                tf = tf_map.get(term, 0.0)
                if tf <= 0.0:
                    continue
                idf = self.idf.get(term, 0.0)
                denom = tf + norm_factor
                contrib = idf * ((tf * (self.k1 + 1.0)) / denom) * (1.0 + 0.1 * (qtf - 1))
                total_score += contrib
                term_contribs[term] = round(contrib, 4)

            if total_score > 0.0:
                scored.append((self.doc_ids[idx], round(total_score, 6), term_contribs))

        scored.sort(key=lambda x: (-x[1], x[0]))
        return scored[:top_k]

    def search(self, query: str, top_k: int = 10) -> list[tuple[str, float]]:
        """Rank documents by Okapi BM25 score."""
        return [(doc_id, score) for doc_id, score, _ in self.search_with_terms(query, top_k=top_k)]
