"""
Unified Hybrid IR Engine orchestrating Structured SQL/XML, Boolean, TF-IDF,
Okapi BM25, Dense Semantic (FAISS), and Reciprocal Rank Fusion (RRF).
"""

from __future__ import annotations

import html
import re
import time
from pathlib import Path
from typing import Any

from .boolean_index import BooleanInvertedIndex
from .classifier import AcademicDocumentClassifier
from .ingestion import DEFAULT_DATA_DIR, DocumentIngestor, UnifiedDocument
from .lexical_models import BM25Engine, TFIDFEngine
from .preprocessing import TextPreprocessor
from .semantic_engine import SemanticEngine
from .structured_engine import StructuredEngine


class SmartEdUIRSystem:
    """Facade coordinating multi-modal ingestion, indexing, fusion, and faceted filtering."""

    def __init__(
        self,
        data_dir: Path | str | None = None,
        include_structured_in_unified: bool = False,
        use_faiss_cache: bool = True,
    ) -> None:
        self.data_dir = Path(data_dir) if data_dir else DEFAULT_DATA_DIR
        self.preprocessor = TextPreprocessor()
        self.ingestor = DocumentIngestor(self.data_dir)
        self.structured = StructuredEngine(
            self.data_dir / "structured" / "smartedu.db",
            self.data_dir / "structured" / "courses_catalog.xml",
        )

        self.unstructured_docs: list[UnifiedDocument] = self.ingestor.ingest_unstructured()
        self.include_structured_in_unified = include_structured_in_unified
        self.structured_docs: list[UnifiedDocument] = (
            self.ingestor.ingest_structured_projections() if include_structured_in_unified else []
        )

        self.corpus: list[UnifiedDocument] = (
            self.unstructured_docs + self.structured_docs
            if include_structured_in_unified
            else list(self.unstructured_docs)
        )
        self.doc_map: dict[str, UnifiedDocument] = {d.doc_id: d for d in self.corpus}

        self.boolean_index = BooleanInvertedIndex(self.preprocessor)
        self.tfidf_engine = TFIDFEngine(self.preprocessor)
        self.bm25_engine = BM25Engine(k1=1.5, b=0.75, preprocessor=self.preprocessor)
        self.semantic_engine = SemanticEngine(
            cache_dir=self.data_dir / "evaluation" / "cache" if use_faiss_cache else None
        )
        self.classifier = AcademicDocumentClassifier(self.preprocessor)

        self.build_all_indexes(use_faiss_cache=use_faiss_cache)

    def build_all_indexes(self, use_faiss_cache: bool = True) -> dict[str, float]:
        """Build Boolean, TF-IDF, BM25, Semantic FAISS, and ML Classifier indexes."""
        timings: dict[str, float] = {}

        t0 = time.perf_counter()
        self.boolean_index.build(self.corpus)
        timings["boolean_s"] = round(time.perf_counter() - t0, 4)

        t0 = time.perf_counter()
        self.tfidf_engine.build(self.corpus)
        timings["tfidf_s"] = round(time.perf_counter() - t0, 4)

        t0 = time.perf_counter()
        self.bm25_engine.build(self.corpus)
        timings["bm25_s"] = round(time.perf_counter() - t0, 4)

        t0 = time.perf_counter()
        self.semantic_engine.build(self.corpus, use_cache=use_faiss_cache)
        timings["semantic_s"] = round(time.perf_counter() - t0, 4)

        t0 = time.perf_counter()
        self.classifier_report = self.classifier.evaluate_and_fit(self.unstructured_docs)
        timings["classifier_s"] = round(time.perf_counter() - t0, 4)

        return timings

    @staticmethod
    def _matches_filters(doc: UnifiedDocument, filters: dict[str, Any] | None) -> bool:
        """Apply faceted metadata filters across structured and unstructured attributes."""
        if not filters:
            return True
        if filters.get("modality") and doc.source_modality != filters["modality"]:
            return False
        if filters.get("doc_type") and doc.doc_type != filters["doc_type"]:
            return False
        if filters.get("department") and doc.metadata.get("department") != filters["department"]:
            return False
        if filters.get("term") and doc.metadata.get("term") != filters["term"]:
            return False
        if filters.get("standing") and doc.metadata.get("standing") != filters["standing"]:
            return False
        if filters.get("course_code") and doc.linked_course_code != filters["course_code"]:
            return False
        if filters.get("max_gpa") is not None:
            gpa = doc.metadata.get("student_gpa")
            if gpa is None or float(gpa) > float(filters["max_gpa"]):
                return False
        if filters.get("max_attendance") is not None:
            att = doc.metadata.get("student_attendance")
            if att is None or float(att) > float(filters["max_attendance"]):
                return False
        return True

    def _extract_snippet(self, doc: UnifiedDocument, query: str, max_chars: int = 240) -> str:
        """Build an HTML-safe snippet centered on the first matching query term."""
        raw_terms = [t for t in self.preprocessor.tokenize_raw(query) if t not in self.preprocessor.stopwords]
        text = " ".join(doc.body.split())
        if not text:
            return ""
        lower_text = text.lower()
        hit_pos = -1
        for term in raw_terms:
            pos = lower_text.find(term)
            if pos != -1:
                hit_pos = pos
                break
        if hit_pos == -1:
            end = max_chars
            if end < len(text):
                ep = text.rfind(" ", 0, end)
                if ep > 0:
                    end = ep
            snippet = text[:end] + ("..." if end < len(text) else "")
        else:
            start = max(0, hit_pos - 70)
            if start > 0:
                sp = text.find(" ", start)
                if sp != -1 and sp < hit_pos:
                    start = sp + 1
            end = min(len(text), start + max_chars)
            if end < len(text):
                ep = text.rfind(" ", start, end)
                if ep > start:
                    end = ep
            snippet = ("..." if start > 0 else "") + text[start:end] + ("..." if end < len(text) else "")

        escaped = html.escape(snippet)
        for term in sorted(set(raw_terms), key=len, reverse=True):
            if len(term) < 2:
                continue
            pattern = re.compile(rf"({re.escape(term)})", re.IGNORECASE)
            escaped = pattern.sub(r"<mark>\1</mark>", escaped)
        return escaped

    def _fuse_rrf(
        self,
        query: str,
        candidate_k: int,
        rrf_k: int = 20,
        bm25_weight: float = 0.60,
        semantic_weight: float = 0.40,
    ) -> list[dict[str, Any]]:
        """Fuse BM25 and dense Semantic rankings using weighted Reciprocal Rank Fusion + entity boost."""
        bm25_hits = self.bm25_engine.search(query, top_k=candidate_k)
        sem_hits = self.semantic_engine.search(query, top_k=candidate_k)

        bm25_ranks = {doc_id: rank for rank, (doc_id, _) in enumerate(bm25_hits, start=1)}
        bm25_scores = {doc_id: sc for doc_id, sc in bm25_hits}
        sem_ranks = {doc_id: rank for rank, (doc_id, _) in enumerate(sem_hits, start=1)}
        sem_scores = {doc_id: sc for doc_id, sc in sem_hits}

        all_ids = set(bm25_ranks) | set(sem_ranks)
        raw_tokens = set(self.preprocessor.tokenize_raw(query))

        fused: list[dict[str, Any]] = []
        for doc_id in all_ids:
            doc = self.doc_map[doc_id]
            r_bm25 = bm25_ranks.get(doc_id)
            r_sem = sem_ranks.get(doc_id)

            rrf_score = 0.0
            if r_bm25 is not None:
                rrf_score += bm25_weight / (rrf_k + r_bm25)
            if r_sem is not None:
                rrf_score += semantic_weight / (rrf_k + r_sem)

            # Exact-entity tie-breaker boost when query explicitly names student_id or course_code
            entity_boost = 0.0
            if doc.linked_student_id and doc.linked_student_id.lower() in raw_tokens:
                entity_boost += 0.004
            if doc.linked_course_code and doc.linked_course_code.lower() in raw_tokens:
                entity_boost += 0.0015

            fused.append({
                "doc_id": doc_id,
                "score": round(rrf_score + entity_boost, 6),
                "bm25_rank": r_bm25,
                "bm25_score": bm25_scores.get(doc_id),
                "semantic_rank": r_sem,
                "semantic_score": sem_scores.get(doc_id),
                "entity_boost": round(entity_boost, 4),
            })

        fused.sort(key=lambda x: (-x["score"], x["doc_id"]))
        return fused

    def search(
        self,
        query: str,
        mode: str = "hybrid",
        filters: dict[str, Any] | None = None,
        top_k: int = 10,
        rrf_k: int = 20,
        bm25_weight: float = 0.60,
        semantic_weight: float = 0.40,
    ) -> dict[str, Any]:
        """Execute search in the requested mode with faceted filtering and entity-linked context."""
        t0 = time.perf_counter()
        mode_l = mode.lower().strip()
        fetch_k = len(self.corpus) if filters else max(top_k * 2, 20)

        if mode_l == "hybrid":
            raw_items = self._fuse_rrf(
                query, candidate_k=fetch_k, rrf_k=rrf_k,
                bm25_weight=bm25_weight, semantic_weight=semantic_weight,
            )
        elif mode_l == "bm25":
            raw_items = [
                {"doc_id": d, "score": s, "bm25_score": s}
                for d, s in self.bm25_engine.search(query, top_k=fetch_k)
            ]
        elif mode_l == "semantic":
            raw_items = [
                {"doc_id": d, "score": s, "semantic_score": s}
                for d, s in self.semantic_engine.search(query, top_k=fetch_k)
            ]
        elif mode_l == "tfidf":
            raw_items = [
                {"doc_id": d, "score": s}
                for d, s in self.tfidf_engine.search(query, top_k=fetch_k)
            ]
        elif mode_l == "boolean":
            raw_items = [
                {"doc_id": d, "score": s}
                for d, s in self.boolean_index.search(query, top_k=fetch_k)
            ]
        else:
            raise ValueError(f"Unsupported search mode: {mode}")

        results: list[dict[str, Any]] = []
        for item in raw_items:
            doc = self.doc_map[item["doc_id"]]
            if not self._matches_filters(doc, filters):
                continue
            results.append({
                "doc_id": doc.doc_id,
                "source_modality": doc.source_modality,
                "doc_type": doc.doc_type,
                "title": doc.title,
                "snippet": self._extract_snippet(doc, query),
                "score": item["score"],
                "bm25_rank": item.get("bm25_rank"),
                "bm25_score": item.get("bm25_score"),
                "semantic_rank": item.get("semantic_rank"),
                "semantic_score": item.get("semantic_score"),
                "entity_boost": item.get("entity_boost", 0.0),
                "linked_student_id": doc.linked_student_id,
                "linked_course_code": doc.linked_course_code,
                "file_path": doc.file_path,
                "metadata": doc.metadata,
            })
            if len(results) >= top_k:
                break

        latency_ms = round((time.perf_counter() - t0) * 1000.0, 3)
        return {
            "query": query,
            "mode": mode_l,
            "filters": filters or {},
            "latency_ms": latency_ms,
            "total_returned": len(results),
            "results": results,
        }

    def compare_methods(
        self, query: str, filters: dict[str, Any] | None = None, top_k: int = 5
    ) -> dict[str, Any]:
        """Run all 5 unstructured/hybrid retrieval methods on one query side by side."""
        comparison: dict[str, Any] = {}
        for mode in ("boolean", "tfidf", "bm25", "semantic", "hybrid"):
            comparison[mode] = self.search(query, mode=mode, filters=filters, top_k=top_k)
        return {"query": query, "top_k": top_k, "methods": comparison}

    def get_corpus_stats(self) -> dict[str, Any]:
        """Return exact counts across SQLite, XML, unstructured files, and index stats."""
        dept_summary = self.structured.get_department_summary()
        type_counts: dict[str, int] = {}
        for d in self.unstructured_docs:
            type_counts[d.doc_type] = type_counts.get(d.doc_type, 0) + 1

        return {
            "structured_students": sum(r["student_count"] for r in dept_summary),
            "structured_courses_xml": len(self.structured.query_xml_courses()),
            "unstructured_total": len(self.unstructured_docs),
            "unstructured_by_type": type_counts,
            "boolean_index": self.boolean_index.get_stats(),
            "semantic_dimension": self.semantic_engine.dimension,
            "department_summary": dept_summary,
            "classifier_summary": {
                "best_model": self.classifier_report["best_model"],
                "models": {
                    k: {"accuracy": v["accuracy"], "macro_f1": v["macro_f1"]}
                    for k, v in self.classifier_report["models"].items()
                },
            },
        }
