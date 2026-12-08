"""
Comprehensive IR evaluation, latency benchmarking, and scalability stress test.

Computes:
- P@5, P@10, R@5, R@10, F1@5, MAP, MRR, NDCG@5, NDCG@10, 11-pt PR curves
- Unstructured (U1-U12) overall and by subtype (Exact/Keyword, Topical, Semantic/Paraphrased)
- Cross-Modal Hybrid (H1-H8) with faceted metadata filters
- Structured SQL & XML XPath (S1-S10)
- Mean and P95 latency (ms) with 5 warm-up + 20 timed iterations (structured) and 2 warm-up + 8 timed iterations (unstructured/hybrid)
- 1x-10x corpus scalability stress test (80 to 800 documents)
- 5-fold stratified CV ML document classification benchmark
"""

from __future__ import annotations

import gc
import json
import math
import time
from pathlib import Path
from typing import Any

import numpy as np

from .boolean_index import BooleanInvertedIndex
from .hybrid_engine import SmartEdUIRSystem
from .ingestion import DEFAULT_DATA_DIR, UnifiedDocument, parse_pdf_file
from .lexical_models import BM25Engine, TFIDFEngine
from .preprocessing import TextPreprocessor
from .semantic_engine import SemanticEngine

MODELS = ("boolean", "tfidf", "bm25", "semantic", "hybrid")
MODEL_LABELS = {
    "boolean": "Boolean Index",
    "tfidf": "TF-IDF VSM",
    "bm25": "Okapi BM25",
    "semantic": "Semantic (MiniLM+FAISS)",
    "hybrid": "Hybrid RRF (BM25+Semantic)",
}


def precision_at_k(ranked_ids: list[str], relevant: dict[str, int], k: int) -> float:
    if k <= 0:
        return 0.0
    top_k = ranked_ids[:k]
    if not top_k:
        return 0.0
    hits = sum(1 for d in top_k if relevant.get(d, 0) > 0)
    return hits / len(top_k) if len(top_k) == k else hits / k


def recall_at_k(ranked_ids: list[str], relevant: dict[str, int], k: int) -> float:
    total_rel = sum(1 for v in relevant.values() if v > 0)
    if total_rel == 0:
        return 0.0
    hits = sum(1 for d in ranked_ids[:k] if relevant.get(d, 0) > 0)
    return hits / total_rel


def f1_at_k(ranked_ids: list[str], relevant: dict[str, int], k: int) -> float:
    p = precision_at_k(ranked_ids, relevant, k)
    r = recall_at_k(ranked_ids, relevant, k)
    return (2 * p * r / (p + r)) if (p + r) > 0 else 0.0


def average_precision(ranked_ids: list[str], relevant: dict[str, int]) -> float:
    total_rel = sum(1 for v in relevant.values() if v > 0)
    if total_rel == 0:
        return 0.0
    hits = 0
    sum_prec = 0.0
    for idx, doc_id in enumerate(ranked_ids, start=1):
        if relevant.get(doc_id, 0) > 0:
            hits += 1
            sum_prec += hits / idx
    return sum_prec / total_rel


def reciprocal_rank(ranked_ids: list[str], relevant: dict[str, int]) -> float:
    for idx, doc_id in enumerate(ranked_ids, start=1):
        if relevant.get(doc_id, 0) > 0:
            return 1.0 / idx
    return 0.0


def ndcg_at_k(ranked_ids: list[str], relevant: dict[str, int], k: int) -> float:
    def dcg(rels: list[int]) -> float:
        return sum((2**rel - 1) / math.log2(idx + 2) for idx, rel in enumerate(rels))

    actual_rels = [relevant.get(d, 0) for d in ranked_ids[:k]]
    ideal_rels = sorted((v for v in relevant.values() if v > 0), reverse=True)[:k]
    idcg = dcg(ideal_rels)
    if idcg == 0.0:
        return 0.0
    return dcg(actual_rels) / idcg


def interpolated_pr_curve(ranked_ids: list[str], relevant: dict[str, int]) -> list[float]:
    """Compute 11-point interpolated precision at recall levels 0.0, 0.1, ..., 1.0."""
    total_rel = sum(1 for v in relevant.values() if v > 0)
    if total_rel == 0:
        return [0.0] * 11
    precisions: list[float] = []
    recalls: list[float] = []
    hits = 0
    for idx, doc_id in enumerate(ranked_ids, start=1):
        if relevant.get(doc_id, 0) > 0:
            hits += 1
            precisions.append(hits / idx)
            recalls.append(hits / total_rel)

    levels = [i / 10.0 for i in range(11)]
    interp: list[float] = []
    for r_lvl in levels:
        valid = [p for p, r in zip(precisions, recalls) if r >= r_lvl - 1e-12]
        interp.append(max(valid) if valid else 0.0)
    return interp


def evaluate_query_set(
    system: SmartEdUIRSystem,
    queries: list[dict[str, Any]],
    mode: str,
    use_filters: bool = False,
) -> dict[str, Any]:
    """Evaluate a single retrieval mode over a list of graded-relevance queries."""
    metrics_list: list[dict[str, float]] = []
    pr_curves: list[list[float]] = []
    latencies_ms: list[float] = []
    per_query_details: list[dict[str, Any]] = []

    for q in queries:
        q_text = q["query"]
        rel = q["relevant_docs"]
        filters = q.get("filters") if use_filters else None

        full_k = len(system.corpus)
        # 2 warm-up runs
        for _ in range(2):
            system.search(q_text, mode=mode, filters=filters, top_k=full_k)

        # 8 timed iterations (sufficient for stable mean & P95 without excessive CPU encode time)
        for _ in range(8):
            t0 = time.perf_counter()
            resp = system.search(q_text, mode=mode, filters=filters, top_k=full_k)
            latencies_ms.append((time.perf_counter() - t0) * 1000.0)

        ranked_ids = [r["doc_id"] for r in resp["results"]]
        m = {
            "p5": precision_at_k(ranked_ids, rel, 5),
            "p10": precision_at_k(ranked_ids, rel, 10),
            "r5": recall_at_k(ranked_ids, rel, 5),
            "r10": recall_at_k(ranked_ids, rel, 10),
            "f1_5": f1_at_k(ranked_ids, rel, 5),
            "map": average_precision(ranked_ids, rel),
            "mrr": reciprocal_rank(ranked_ids, rel),
            "ndcg5": ndcg_at_k(ranked_ids, rel, 5),
            "ndcg10": ndcg_at_k(ranked_ids, rel, 10),
        }
        metrics_list.append(m)
        pr_curves.append(interpolated_pr_curve(ranked_ids, rel))
        per_query_details.append({
            "query_id": q["query_id"],
            "subtype": q.get("subtype", "Hybrid"),
            "top_3_ids": ranked_ids[:3],
            "ndcg5": round(m["ndcg5"], 4),
            "map": round(m["map"], 4),
        })

    agg = {
        k: round(float(np.mean([m[k] for m in metrics_list])), 4)
        for k in ("p5", "p10", "r5", "r10", "f1_5", "map", "mrr", "ndcg5", "ndcg10")
    }
    agg["mean_latency_ms"] = round(float(np.mean(latencies_ms)), 3)
    agg["p95_latency_ms"] = round(float(np.percentile(latencies_ms, 95)), 3)
    agg["pr_curve_11pt"] = [round(float(x), 4) for x in np.mean(pr_curves, axis=0)]
    agg["per_query"] = per_query_details
    return agg


def evaluate_structured(system: SmartEdUIRSystem, queries: list[dict[str, Any]]) -> dict[str, Any]:
    """Evaluate SQLite and XML XPath structured queries (S1-S10)."""
    all_latencies: list[float] = []
    sql_latencies: list[float] = []
    xml_latencies: list[float] = []
    exact_matches = 0
    precisions: list[float] = []
    recalls: list[float] = []

    for q in queries:
        expected = set(q["expected_ids"])
        subtype = q["subtype"]

        def _run_one() -> set[str]:
            if subtype == "SQL":
                rows = system.structured.search_students(**q["params"])
                return {r["student_id"] for r in rows}
            rows = system.structured.query_xml_courses(xpath_expr=q["xpath"])
            return {r["course_code"] for r in rows}

        for _ in range(5):
            _run_one()

        for _ in range(20):
            t0 = time.perf_counter()
            got = _run_one()
            dt = (time.perf_counter() - t0) * 1000.0
            all_latencies.append(dt)
            if subtype == "SQL":
                sql_latencies.append(dt)
            else:
                xml_latencies.append(dt)

        if got == expected:
            exact_matches += 1
        p = len(got & expected) / len(got) if got else 0.0
        r = len(got & expected) / len(expected) if expected else 1.0
        precisions.append(p)
        recalls.append(r)

    mean_p = float(np.mean(precisions))
    mean_r = float(np.mean(recalls))
    f1 = (2 * mean_p * mean_r / (mean_p + mean_r)) if (mean_p + mean_r) > 0 else 0.0
    return {
        "total_queries": len(queries),
        "exact_match_rate": round(exact_matches / len(queries), 4),
        "precision": round(mean_p, 4),
        "recall": round(mean_r, 4),
        "f1": round(f1, 4),
        "mean_latency_ms": round(float(np.mean(all_latencies)), 3),
        "p95_latency_ms": round(float(np.percentile(all_latencies, 95)), 3),
        "sql_mean_latency_ms": round(float(np.mean(sql_latencies)), 3),
        "xml_mean_latency_ms": round(float(np.mean(xml_latencies)), 3),
    }


def run_scalability_benchmark(
    base_docs: list[UnifiedDocument],
    semantic_engine: SemanticEngine,
    sample_queries: list[str],
) -> list[dict[str, Any]]:
    """Stress-test indexing time and median query latency across 1x, 2x, 5x, 10x corpus sizes."""
    pre = TextPreprocessor()
    results: list[dict[str, Any]] = []

    for factor in (1, 2, 5, 10):
        scaled_docs: list[UnifiedDocument] = []
        for rep in range(factor):
            for d in base_docs:
                scaled_docs.append(
                    UnifiedDocument(
                        doc_id=f"{d.doc_id}_r{rep}",
                        source_modality=d.source_modality,
                        doc_type=d.doc_type,
                        title=d.title,
                        body=d.body,
                        linked_student_id=d.linked_student_id,
                        linked_course_code=d.linked_course_code,
                        metadata=d.metadata,
                    )
                )

        b_idx = BooleanInvertedIndex(pre)
        t_idx = TFIDFEngine(pre)
        bm_idx = BM25Engine(preprocessor=pre)
        sem_idx = object.__new__(SemanticEngine)
        sem_idx.model_name = semantic_engine.model_name
        sem_idx.cache_dir = None
        sem_idx.chunk_words = semantic_engine.chunk_words
        sem_idx.chunk_overlap = semantic_engine.chunk_overlap
        sem_idx.model = semantic_engine.model  # reuse loaded transformer weights without reloading from disk
        sem_idx.doc_ids = []
        sem_idx.chunk_doc_ids = []
        sem_idx.index = None
        sem_idx.dimension = semantic_engine.dimension

        t0 = time.perf_counter()
        b_idx.build(scaled_docs)
        b_build = time.perf_counter() - t0

        t0 = time.perf_counter()
        t_idx.build(scaled_docs)
        t_build = time.perf_counter() - t0

        t0 = time.perf_counter()
        bm_idx.build(scaled_docs)
        bm_build = time.perf_counter() - t0

        t0 = time.perf_counter()
        sem_idx.build(scaled_docs, use_cache=False)
        sem_build = time.perf_counter() - t0

        def _avg_ms(fn) -> float:
            gc.collect()
            for q in sample_queries[:3]:
                fn(q, top_k=10)
            times = []
            for q in sample_queries:
                for _ in range(10):
                    st = time.perf_counter()
                    fn(q, top_k=10)
                    times.append((time.perf_counter() - st) * 1000.0)
            return round(float(np.median(times)), 3)

        doc_map = {d.doc_id: d for d in scaled_docs}

        def _hybrid_search(query: str, top_k: int = 10) -> list[tuple[str, float]]:
            cand_k = max(top_k * 2, 20)
            bm25_hits = bm_idx.search(query, top_k=cand_k)
            sem_hits = sem_idx.search(query, top_k=cand_k)
            bm25_ranks = {doc_id: rank for rank, (doc_id, _) in enumerate(bm25_hits, start=1)}
            sem_ranks = {doc_id: rank for rank, (doc_id, _) in enumerate(sem_hits, start=1)}
            raw_tokens = set(pre.tokenize_raw(query))
            fused: list[tuple[str, float]] = []
            for doc_id in set(bm25_ranks) | set(sem_ranks):
                doc = doc_map[doc_id]
                score = 0.0
                if doc_id in bm25_ranks:
                    score += 0.60 / (20 + bm25_ranks[doc_id])
                if doc_id in sem_ranks:
                    score += 0.40 / (20 + sem_ranks[doc_id])
                if doc.linked_student_id and doc.linked_student_id.lower() in raw_tokens:
                    score += 0.004
                if doc.linked_course_code and doc.linked_course_code.lower() in raw_tokens:
                    score += 0.0015
                fused.append((doc_id, score))
            fused.sort(key=lambda x: (-x[1], x[0]))
            return fused[:top_k]

        bm25_ms = _avg_ms(bm_idx.search)
        sem_ms = _avg_ms(sem_idx.search)
        hybrid_ms = _avg_ms(_hybrid_search)
        results.append({
            "scale_factor": f"{factor}x",
            "num_docs": len(scaled_docs),
            "build_time_s": {
                "boolean": round(b_build, 4),
                "tfidf": round(t_build, 4),
                "bm25": round(bm_build, 4),
                "semantic": round(sem_build, 4),
                "hybrid": round(bm_build + sem_build, 4),
            },
            "query_latency_ms": {
                "boolean": _avg_ms(b_idx.search),
                "tfidf": _avg_ms(t_idx.search),
                "bm25": bm25_ms,
                "semantic": sem_ms,
                "hybrid": hybrid_ms,
            },
        })

    return results


def run_ablation_study(system: SmartEdUIRSystem, u_queries: list[dict[str, Any]]) -> dict[str, Any]:
    """Evaluate strict vs. OR-fallback Boolean and RRF hyperparameter sensitivity on U1-U12."""
    full_k = len(system.corpus)
    bool_rows: list[dict[str, Any]] = []
    for label, fb in (("Strict Boolean (AND only)", False), ("Extended Boolean (OR fallback)", True)):
        maps, mrrs, ndcgs, p5s, r10s = [], [], [], [], []
        zero_hits = 0
        for q in u_queries:
            hits = system.boolean_index.search(q["query"], top_k=full_k, fallback_or=fb)
            if not hits:
                zero_hits += 1
            ranked_ids = [d for d, _ in hits]
            rel = q["relevant_docs"]
            maps.append(average_precision(ranked_ids, rel))
            mrrs.append(reciprocal_rank(ranked_ids, rel))
            ndcgs.append(ndcg_at_k(ranked_ids, rel, 5))
            p5s.append(precision_at_k(ranked_ids, rel, 5))
            r10s.append(recall_at_k(ranked_ids, rel, 10))
        bool_rows.append({
            "label": label,
            "fallback_or": fb,
            "map": round(float(np.mean(maps)), 4),
            "mrr": round(float(np.mean(mrrs)), 4),
            "ndcg5": round(float(np.mean(ndcgs)), 4),
            "p5": round(float(np.mean(p5s)), 4),
            "r10": round(float(np.mean(r10s)), 4),
            "zero_hit_queries": zero_hits,
        })

    rrf_configs = [
        ("RRF (k=10, 0.60/0.40)", 10, 0.60, 0.40),
        ("RRF (k=20, 0.60/0.40, default)", 20, 0.60, 0.40),
        ("RRF (k=60, 0.60/0.40)", 60, 0.60, 0.40),
        ("RRF (k=20, 0.30/0.70)", 20, 0.30, 0.70),
        ("RRF (k=20, 0.50/0.50)", 20, 0.50, 0.50),
        ("RRF (k=20, 0.80/0.20)", 20, 0.80, 0.20),
    ]
    rrf_rows: list[dict[str, Any]] = []
    for label, rk, wb, ws in rrf_configs:
        maps, ndcgs, p5s, r10s, exact_n, para_n = [], [], [], [], [], []
        for q in u_queries:
            resp = system.search(q["query"], mode="hybrid", top_k=full_k, rrf_k=rk, bm25_weight=wb, semantic_weight=ws)
            ranked_ids = [r["doc_id"] for r in resp["results"]]
            rel = q["relevant_docs"]
            maps.append(average_precision(ranked_ids, rel))
            n5 = ndcg_at_k(ranked_ids, rel, 5)
            ndcgs.append(n5)
            p5s.append(precision_at_k(ranked_ids, rel, 5))
            r10s.append(recall_at_k(ranked_ids, rel, 10))
            if q["subtype"] == "Exact/Keyword":
                exact_n.append(n5)
            elif q["subtype"] == "Semantic/Paraphrased":
                para_n.append(n5)
        rrf_rows.append({
            "label": label,
            "rrf_k": rk,
            "bm25_weight": wb,
            "semantic_weight": ws,
            "map": round(float(np.mean(maps)), 4),
            "ndcg5": round(float(np.mean(ndcgs)), 4),
            "p5": round(float(np.mean(p5s)), 4),
            "r10": round(float(np.mean(r10s)), 4),
            "exact_ndcg5": round(float(np.mean(exact_n)), 4),
            "paraphrased_ndcg5": round(float(np.mean(para_n)), 4),
        })

    return {"boolean_ablation": bool_rows, "rrf_grid": rrf_rows}


def run_multipage_chunking_check(semantic_engine: SemanticEngine, base_dir: Path) -> dict[str, Any]:
    """Verify MaxP passage chunking recovers tail concepts in ~1,500-word reports beyond MiniLM's 256-token window."""
    filler_a = " ".join(["Institutional administrative review of semester enrollment schedules and classroom allocation."] * 140)
    filler_b = " ".join(["General curriculum committee minutes covering term dates and academic calendar updates."] * 140)
    tail_topic = (
        "Section 8 Experimental Conclusion: Zero-noise extrapolation for quantum error mitigation "
        "in superconducting transmon qubits reduced circuit readout variance by 34 percent."
    )
    docs = [
        UnifiedDocument(doc_id="LONG-D1", source_modality="unstructured", doc_type="PDF Report", title="Semester Overview 1", body=filler_a),
        UnifiedDocument(doc_id="LONG-D2", source_modality="unstructured", doc_type="PDF Report", title="Semester Overview 2", body=filler_b),
        UnifiedDocument(doc_id="LONG-TARGET", source_modality="unstructured", doc_type="PDF Report", title="Annual Curriculum Appendix", body=f"{filler_a} {tail_topic} {filler_b[:200]}"),
        UnifiedDocument(doc_id="LONG-D3", source_modality="unstructured", doc_type="PDF Report", title="Facilities Summary", body=filler_a),
    ]
    query = "reducing superconducting qubit circuit errors via zero-noise extrapolation"

    def _run_with_window(win: int, ovl: int) -> tuple[int, list[tuple[str, float]]]:
        eng = object.__new__(SemanticEngine)
        eng.model_name = semantic_engine.model_name
        eng.cache_dir = None
        eng.chunk_words = win
        eng.chunk_overlap = ovl
        eng.model = semantic_engine.model
        eng.doc_ids = []
        eng.chunk_doc_ids = []
        eng.index = None
        eng.dimension = semantic_engine.dimension
        eng.build(docs, use_cache=False)
        return len(eng.chunk_doc_ids), eng.search(query, top_k=4)

    unchunked_chunks, unchunked_hits = _run_with_window(100000, 0)
    chunked_chunks, chunked_hits = _run_with_window(180, 40)

    unchunked_rank = next((i for i, (d, _) in enumerate(unchunked_hits, 1) if d == "LONG-TARGET"), -1)
    chunked_rank = next((i for i, (d, _) in enumerate(chunked_hits, 1) if d == "LONG-TARGET"), -1)

    pdf_stats: dict[str, int] = {}
    report_pdf = base_dir / "COMP1859_SmartEdU_IR_Report.pdf"
    if report_pdf.exists():
        text, pages = parse_pdf_file(report_pdf)
        chunks = SemanticEngine._chunk_text(text, chunk_words=180, overlap=40)
        pdf_stats = {
            "pages": pages,
            "extracted_words": len(text.split()),
            "chunks_created": len(chunks),
        }

    return {
        "target_word_offset": len(filler_a.split()),
        "unchunked_total_vectors": unchunked_chunks,
        "unchunked_target_rank": unchunked_rank,
        "unchunked_target_score": next((s for d, s in unchunked_hits if d == "LONG-TARGET"), 0.0),
        "chunked_total_vectors": chunked_chunks,
        "chunked_target_rank": chunked_rank,
        "chunked_target_score": next((s for d, s in chunked_hits if d == "LONG-TARGET"), 0.0),
        "real_pdf_check": pdf_stats,
    }


def run_real_coursework_stress_test(semantic_engine: SemanticEngine, real_dir: Path) -> dict[str, Any]:
    """Benchmark Unchunked vs. MaxP Chunked Semantic, BM25, and Hybrid RRF on 6 real multi-page PDFs + 1 scanned PDF."""
    if not real_dir.exists():
        return {"available": False}

    specs = [
        ("REAL-CV", "real_cv.pdf", "Computer Vision", "directional gradient edge operators and SVD linear point-pair equations for geometric image alignment"),
        ("REAL-DSA", "real_dsa.pdf", "Data Structures & Algorithms", "spatial latitude longitude bucketing to avoid quadratic pairwise hotel similarity checks"),
        ("REAL-APP", "real_app.pdf", "Application Development", "persisting person objects to MongoDB Community Server with connection error handling in desktop forms"),
        ("REAL-UIUX", "real_uiux.pdf", "UI/UX Design", "mobile typography clarity for inventory entry and fast stepper controls for logging staff waste reduction"),
        ("REAL-AI", "real_ai.pdf", "AI & Data Science", "principal component variance capture and feature scaling before kNN Euclidean distance on housing datasets"),
        ("REAL-WEB", "real_web.pdf", "Web Programming", "student forum roadmap adding SMTP password reset emails, question pagination, and WCAG 2.1 accessibility"),
    ]
    ocr_file = real_dir / "real_scan_ocr.pdf"

    file_stats: list[dict[str, Any]] = []
    docs: list[UnifiedDocument] = []
    queries: list[tuple[str, str]] = []

    for doc_id, fname, domain, query in specs:
        fpath = real_dir / fname
        if not fpath.exists():
            continue
        text, pages = parse_pdf_file(fpath)
        words = len(text.split())
        file_stats.append({
            "doc_id": doc_id,
            "domain": domain,
            "pages": pages,
            "words": words,
            "ocr_required": words == 0,
        })
        if words > 0:
            docs.append(UnifiedDocument(
                doc_id=doc_id,
                source_modality="unstructured",
                doc_type="PDF Report",
                title=f"{domain} Coursework Report",
                body=text,
            ))
            queries.append((doc_id, query))

    if ocr_file.exists():
        ocr_text, ocr_pages = parse_pdf_file(ocr_file)
        ocr_words = len(ocr_text.split())
        file_stats.append({
            "doc_id": "REAL-SCAN",
            "domain": "Image-Only PDF (OCR Edge Case)",
            "pages": ocr_pages,
            "words": ocr_words,
            "ocr_required": ocr_words == 0,
        })

    if not docs:
        return {"available": False}

    pre = TextPreprocessor()

    def _make_sem(win: int, ovl: int) -> SemanticEngine:
        eng = object.__new__(SemanticEngine)
        eng.model_name = semantic_engine.model_name
        eng.cache_dir = None
        eng.chunk_words = win
        eng.chunk_overlap = ovl
        eng.model = semantic_engine.model
        eng.doc_ids = []
        eng.chunk_doc_ids = []
        eng.index = None
        eng.dimension = semantic_engine.dimension
        return eng

    t0 = time.perf_counter()
    sem_unchunked = _make_sem(100000, 0)
    sem_unchunked.build(docs, use_cache=False)
    unchunked_build = time.perf_counter() - t0

    t0 = time.perf_counter()
    sem_maxp = _make_sem(180, 40)
    sem_maxp.build(docs, use_cache=False)
    maxp_build = time.perf_counter() - t0

    t0 = time.perf_counter()
    bm25 = BM25Engine(k1=1.5, b=0.75, preprocessor=pre)
    bm25.build(docs)
    bm25_build = time.perf_counter() - t0

    def _hybrid_real(q: str, top_k: int = 6) -> list[tuple[str, float]]:
        b_hits = bm25.search(q, top_k=len(docs))
        s_hits = sem_maxp.search(q, top_k=len(docs))
        b_ranks = {d: r for r, (d, _) in enumerate(b_hits, 1)}
        s_ranks = {d: r for r, (d, _) in enumerate(s_hits, 1)}
        fused = []
        for did in set(b_ranks) | set(s_ranks):
            sc = (0.60 / (20 + b_ranks[did]) if did in b_ranks else 0.0) + (0.40 / (20 + s_ranks[did]) if did in s_ranks else 0.0)
            fused.append((did, round(sc, 6)))
        fused.sort(key=lambda x: (-x[1], x[0]))
        return fused[:top_k]

    def _eval_real(label: str, search_fn, build_s: float, dense: bool = False) -> dict[str, Any]:
        hits1 = 0
        rrs: list[float] = []
        target_scores: list[float] = []
        latencies: list[float] = []
        per_q: list[dict[str, Any]] = []
        for target_id, q_txt in queries:
            for _ in range(2):
                search_fn(q_txt, top_k=len(docs))
            for _ in range(5):
                ts = time.perf_counter()
                res = search_fn(q_txt, top_k=len(docs))
                latencies.append((time.perf_counter() - ts) * 1000.0)
            ranked = [d for d, _ in res]
            rank = ranked.index(target_id) + 1 if target_id in ranked else len(docs) + 1
            if rank == 1:
                hits1 += 1
            rrs.append(1.0 / rank if rank <= len(docs) else 0.0)
            t_sc = next((s for d, s in res if d == target_id), 0.0)
            target_scores.append(t_sc)
            per_q.append({"target_id": target_id, "rank": rank, "score": round(float(t_sc), 4)})
        out: dict[str, Any] = {
            "label": label,
            "hit_at_1": round(hits1 / len(queries), 4),
            "mrr": round(float(np.mean(rrs)), 4),
            "build_time_s": round(build_s, 3),
            "median_latency_ms": round(float(np.median(latencies)), 2),
            "per_query": per_q,
        }
        if dense:
            out["mean_target_cosine"] = round(float(np.mean(target_scores)), 4)
        return out

    models = [
        _eval_real("Unchunked Semantic (256-tok cap)", sem_unchunked.search, unchunked_build, dense=True),
        _eval_real("Chunked MaxP Semantic (180w/40w)", sem_maxp.search, maxp_build, dense=True),
        _eval_real("Okapi BM25", bm25.search, bm25_build, dense=False),
        _eval_real("Hybrid RRF (BM25 + MaxP)", _hybrid_real, round(bm25_build + maxp_build, 3), dense=False),
    ]

    text_stats = [s for s in file_stats if not s["ocr_required"]]
    ocr_stats = [s for s in file_stats if s["ocr_required"]]
    return {
        "available": True,
        "text_pdfs": len(text_stats),
        "ocr_flagged_pdfs": len(ocr_stats),
        "text_pages": sum(s["pages"] for s in text_stats),
        "ocr_pages": sum(s["pages"] for s in ocr_stats),
        "total_pages": sum(s["pages"] for s in file_stats),
        "total_words": sum(s["words"] for s in text_stats),
        "total_chunks": len(sem_maxp.chunk_doc_ids),
        "files": file_stats,
        "models": models,
    }


def run_full_evaluation(data_dir: Path | str | None = None) -> dict[str, Any]:
    """Execute the full benchmark suite and persist benchmark_results.json."""
    d_dir = Path(data_dir) if data_dir else DEFAULT_DATA_DIR
    system = SmartEdUIRSystem(data_dir=d_dir, include_structured_in_unified=False, use_faiss_cache=True)

    eval_queries = json.loads((d_dir / "evaluation" / "eval_queries.json").read_text(encoding="utf-8"))
    s_queries = eval_queries["structured_queries"]
    u_queries = eval_queries["unstructured_queries"]
    h_queries = eval_queries["hybrid_queries"]

    structured_results = evaluate_structured(system, s_queries)

    unstructured_results: dict[str, Any] = {}
    subtype_results: dict[str, dict[str, Any]] = {}
    for mode in MODELS:
        unstructured_results[mode] = evaluate_query_set(system, u_queries, mode=mode, use_filters=False)

    for subtype in ("Exact/Keyword", "Topical", "Semantic/Paraphrased"):
        sub_qs = [q for q in u_queries if q["subtype"] == subtype]
        subtype_results[subtype] = {
            mode: evaluate_query_set(system, sub_qs, mode=mode, use_filters=False)
            for mode in MODELS
        }

    hybrid_results = {
        mode: evaluate_query_set(system, h_queries, mode=mode, use_filters=True)
        for mode in MODELS
    }

    # Combined 20 unstructured + cross-modal queries
    combined_qs = u_queries + h_queries
    combined_results = {
        mode: evaluate_query_set(system, combined_qs, mode=mode, use_filters=True)
        for mode in MODELS
    }

    sample_q_texts = [q["query"] for q in u_queries[:6]]
    scalability = run_scalability_benchmark(system.unstructured_docs, system.semantic_engine, sample_q_texts)

    # Paired bootstrap comparison (Hybrid RRF vs. Okapi BM25 on U1-U12 NDCG@5)
    hyb_ndcg = np.array([q["ndcg5"] for q in unstructured_results["hybrid"]["per_query"]], dtype=float)
    bm25_ndcg = np.array([q["ndcg5"] for q in unstructured_results["bm25"]["per_query"]], dtype=float)
    diffs = hyb_ndcg - bm25_ndcg
    rng = np.random.default_rng(42)
    boot_means = [float(np.mean(rng.choice(diffs, size=len(diffs), replace=True))) for _ in range(2000)]
    stat_cmp = {
        "n_queries": int(len(diffs)),
        "hybrid_vs_bm25_ndcg5_mean_delta": round(float(np.mean(diffs)), 4),
        "bootstrap_ci95": [
            round(float(np.percentile(boot_means, 2.5)), 4),
            round(float(np.percentile(boot_means, 97.5)), 4),
        ],
        "wins_ties_losses": {
            "wins": int(np.sum(diffs > 1e-9)),
            "ties": int(np.sum(np.abs(diffs) <= 1e-9)),
            "losses": int(np.sum(diffs < -1e-9)),
        },
    }

    ablation_study = run_ablation_study(system, u_queries)
    classifier_ablation = system.classifier.evaluate_body_only_ablation(system.unstructured_docs)
    multipage_check = run_multipage_chunking_check(system.semantic_engine, d_dir.parent)
    real_stress = run_real_coursework_stress_test(system.semantic_engine, d_dir / "real_stress_pdfs")

    payload = {
        "corpus_stats": system.get_corpus_stats(),
        "structured_benchmark": structured_results,
        "unstructured_benchmark": unstructured_results,
        "unstructured_by_subtype": subtype_results,
        "cross_modal_hybrid_benchmark": hybrid_results,
        "combined_unstructured_and_hybrid": combined_results,
        "classifier_benchmark": system.classifier_report,
        "classifier_ablation": classifier_ablation,
        "ablation_study": ablation_study,
        "multipage_chunking_check": multipage_check,
        "real_coursework_stress_test": real_stress,
        "scalability_benchmark": scalability,
        "statistical_comparison": stat_cmp,
    }

    out_path = d_dir / "evaluation" / "benchmark_results.json"
    out_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return payload


if __name__ == "__main__":
    res = run_full_evaluation()
    print("=== STRUCTURED (SQL + XML) ===")
    print(res["structured_benchmark"])
    print("\n=== UNSTRUCTURED (U1-U12) ===")
    for m, vals in res["unstructured_benchmark"].items():
        print(
            f"{m:10s} | MAP={vals['map']:.4f} | MRR={vals['mrr']:.4f} | "
            f"NDCG@5={vals['ndcg5']:.4f} | P@5={vals['p5']:.4f} | R@10={vals['r10']:.4f} | "
            f"Mean={vals['mean_latency_ms']:.2f}ms | P95={vals['p95_latency_ms']:.2f}ms"
        )
    print("\n=== BY SUBTYPE (NDCG@5) ===")
    for st, modes in res["unstructured_by_subtype"].items():
        row = " | ".join(f"{m}={modes[m]['ndcg5']:.4f}" for m in MODELS)
        print(f"{st:22s}: {row}")
    print("\n=== CROSS-MODAL HYBRID (H1-H8) ===")
    for m, vals in res["cross_modal_hybrid_benchmark"].items():
        print(f"{m:10s} | MAP={vals['map']:.4f} | NDCG@5={vals['ndcg5']:.4f} | P@5={vals['p5']:.4f}")
    print("\n=== CLASSIFIER 5-FOLD CV ===")
    for cname, cvals in res["classifier_benchmark"]["models"].items():
        print(f"{cname:25s}: Acc={cvals['accuracy']:.4f}, Macro-F1={cvals['macro_f1']:.4f}")
