"""Automated pytest suite verifying SmartEdU Academic IR System components."""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pytest

from src.boolean_index import BooleanInvertedIndex
from src.evaluate import average_precision, ndcg_at_k, precision_at_k, recall_at_k
from src.hybrid_engine import SmartEdUIRSystem
from src.ingestion import DocumentIngestor
from src.preprocessing import TextPreprocessor

COURSEWORK_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = COURSEWORK_DIR / "data"


@pytest.fixture(scope="module")
def ir_system() -> SmartEdUIRSystem:
    return SmartEdUIRSystem(data_dir=DATA_DIR, include_structured_in_unified=False, use_faiss_cache=True)


def test_corpus_integrity() -> None:
    conn = sqlite3.connect(DATA_DIR / "structured" / "smartedu.db")
    assert conn.execute("SELECT COUNT(*) FROM students").fetchone()[0] == 120
    assert conn.execute("SELECT COUNT(*) FROM courses").fetchone()[0] == 16
    assert conn.execute("SELECT COUNT(*) FROM enrollments").fetchone()[0] == 480
    assert conn.execute("SELECT COUNT(*) FROM attendance").fetchone()[0] == 960
    conn.close()

    manifest = json.loads((DATA_DIR / "unstructured" / "manifest.json").read_text(encoding="utf-8"))
    assert len(manifest) == 80


def test_multi_format_ingestion() -> None:
    ingestor = DocumentIngestor(DATA_DIR)
    docs = ingestor.ingest_unstructured()
    assert len(docs) == 80
    types = {d.doc_type for d in docs}
    assert types == {"PDF Report", "Assignment", "Advising Email", "Course Feedback"}
    assert all(len(d.body) > 40 for d in docs)
    assert all(d.linked_student_id is not None for d in docs)


def test_structured_sql_and_injection_safety(ir_system: SmartEdUIRSystem) -> None:
    probation_cs = ir_system.structured.search_students(
        department="Computer Science", standing="Academic Probation"
    )
    assert len(probation_cs) > 0
    assert all(
        r["department"] == "Computer Science" and r["standing"] == "Academic Probation"
        for r in probation_cs
    )
    # Parameterized SQL injection attempt must return 0 rows and never raise/drop
    inj = ir_system.structured.search_students(keyword="'; DROP TABLE students; --")
    assert inj == []


def test_xml_xpath_retrieval(ir_system: SmartEdUIRSystem) -> None:
    cs_courses = ir_system.structured.query_xml_courses(department="Computer Science")
    assert {c["course_code"] for c in cs_courses} == {"CS101", "CS204", "CS301", "CS405"}

    prereq_cs204 = ir_system.structured.query_xml_courses(prereq_code="CS204")
    assert "CS301" in {c["course_code"] for c in prereq_cs204}


def test_boolean_operators(ir_system: SmartEdUIRSystem) -> None:
    and_hits = ir_system.boolean_index.search("bm25 AND faiss", top_k=20)
    not_hits = ir_system.boolean_index.search("bm25 NOT faiss", top_k=20)
    and_ids = {d for d, _ in and_hits}
    not_ids = {d for d, _ in not_hits}
    assert and_ids.isdisjoint(not_ids)


def test_preprocessor_preserves_academic_ids() -> None:
    pre = TextPreprocessor()
    tokens = pre.process("Student STU-1014 enrolled in CS301 violated SEC-402")
    assert "stu-1014" in tokens
    assert "cs301" in tokens
    assert "sec-402" in tokens


def test_hybrid_rrf_and_entity_linking(ir_system: SmartEdUIRSystem) -> None:
    resp = ir_system.search(
        "student caught copying unattributed material from online blogs",
        mode="hybrid",
        top_k=5,
    )
    assert resp["total_returned"] == 5
    top_doc = resp["results"][0]
    assert top_doc["linked_student_id"] is not None
    assert "student_gpa" in top_doc["metadata"]
    assert "<mark>" in top_doc["snippet"] or len(top_doc["snippet"]) > 20


def test_evaluation_metrics_math() -> None:
    ranked = ["d1", "d2", "d3", "d4", "d5"]
    rel = {"d1": 2, "d3": 1, "d6": 2}
    assert precision_at_k(ranked, rel, 5) == pytest.approx(2 / 5)
    assert recall_at_k(ranked, rel, 5) == pytest.approx(2 / 3)
    # AP: hit at 1 (1/1) + hit at 3 (2/3) divided by 3 total relevant
    assert average_precision(ranked, rel) == pytest.approx((1.0 + 2.0 / 3.0) / 3.0)
    assert 0.0 < ndcg_at_k(ranked, rel, 5) <= 1.0


def test_fastapi_endpoints() -> None:
    from fastapi.testclient import TestClient
    from src.app import app

    client = TestClient(app)
    r_stats = client.get("/api/stats")
    assert r_stats.status_code == 200
    assert r_stats.json()["structured_students"] == 120

    r_search = client.post("/api/search", json={"query": "academic integrity plagiarism", "mode": "hybrid", "top_k": 5})
    assert r_search.status_code == 200
    assert r_search.json()["total_returned"] == 5

    r_stu = client.get("/api/students", params={"department": "Computer Science", "standing": "Academic Probation"})
    assert r_stu.status_code == 200
    assert r_stu.json()["count"] > 0

    r_xml = client.get("/api/xml/courses", params={"department": "Computer Science"})
    assert r_xml.status_code == 200
    assert r_xml.json()["count"] == 4

    r_cmp = client.post("/api/compare", json={"query": "missed morning classes", "top_k": 3})
    assert r_cmp.status_code == 200
    assert set(r_cmp.json()["methods"].keys()) == {"boolean", "tfidf", "bm25", "semantic", "hybrid"}


def test_classifier_evaluation_and_metadata_absent_routing(ir_system: SmartEdUIRSystem, tmp_path: Path) -> None:
    assert ir_system.classifier_report["best_model"] == "Linear SVM"
    assert ir_system.classifier_report["models"]["Linear SVM"]["macro_f1"] >= 0.95
    pred = ir_system.classifier.predict("Subject: Academic Advising Check-In\nFrom: advisor@smartedu.edu\nPlease attend tutoring.")
    assert pred in {"Advising Email", "Assignment", "Course Feedback", "PDF Report"}

    # Verify DocumentIngestor routes metadata-absent entries via classifier.predict()
    orig_manifest = json.loads((DATA_DIR / "unstructured" / "manifest.json").read_text(encoding="utf-8"))
    no_type_entry = dict(orig_manifest[0])
    no_type_entry["doc_type"] = ""
    temp_manifest = tmp_path / "manifest_no_type.json"
    temp_manifest.write_text(json.dumps([no_type_entry]), encoding="utf-8")

    temp_ingestor = DocumentIngestor(DATA_DIR)
    temp_ingestor.manifest_path = temp_manifest
    routed_docs = temp_ingestor.ingest_unstructured(classifier=ir_system.classifier)
    assert len(routed_docs) == 1
    assert routed_docs[0].doc_type in {"Advising Email", "Assignment", "Course Feedback", "PDF Report"}


def test_snippet_word_boundaries_and_u2_course_alignment(ir_system: SmartEdUIRSystem) -> None:
    resp = ir_system.search("plagiarism citation", mode="hybrid", top_k=3)
    for item in resp["results"]:
        raw = item["snippet"].replace("<mark>", "").replace("</mark>", "")
        if raw.startswith("..."):
            # First character after ellipsis must be the start of a word (alphanumeric or quote/punct after space)
            after = raw[3:]
            assert not after.startswith(" ")
        if raw.endswith("..."):
            before = raw[:-3]
            assert not before.endswith(" ")

    eq = json.loads((DATA_DIR / "evaluation" / "eval_queries.json").read_text(encoding="utf-8"))
    u2 = next(q for q in eq["unstructured_queries"] if q["query_id"] == "U2")
    docx6 = next(d for d in ir_system.unstructured_docs if d.doc_id == "DOCX-006")
    assert docx6.linked_course_code in u2["query"]


def test_lexical_semantic_engines_and_cache_fingerprint(ir_system: SmartEdUIRSystem) -> None:
    from src.ingestion import UnifiedDocument

    tfidf_hits = ir_system.tfidf_engine.search("bm25 reciprocal rank fusion", top_k=5)
    bm25_hits = ir_system.bm25_engine.search("bm25 reciprocal rank fusion", top_k=5)
    sem_hits = ir_system.semantic_engine.search("student caught copying unattributed internet prose", top_k=5)
    assert len(tfidf_hits) == 5
    assert len(bm25_hits) == 5
    assert len(sem_hits) == 5

    d1 = [UnifiedDocument(doc_id="D1", source_modality="unstructured", doc_type="PDF Report", title="T", body="alpha beta")]
    d2 = [UnifiedDocument(doc_id="D1", source_modality="unstructured", doc_type="PDF Report", title="T", body="gamma delt")]
    assert len(d1[0].searchable_text) == len(d2[0].searchable_text)
    assert ir_system.semantic_engine._corpus_fingerprint(d1) != ir_system.semantic_engine._corpus_fingerprint(d2)


def test_boolean_hyphen_and_dangling_operator(ir_system: SmartEdUIRSystem) -> None:
    # Multi-word hyphenated token should match documents containing both tokens, not drop the second
    hyphen_hits = ir_system.boolean_index.search("all-MiniLM", top_k=10)
    assert len(hyphen_hits) > 0
    # Operator followed by stopword should not leave a dangling AND that zeroes out results
    dangling_hits = ir_system.boolean_index.search("bm25 AND the", top_k=10)
    assert len(dangling_hits) > 0


def test_xml_xpath_outcome_keyword(ir_system: SmartEdUIRSystem) -> None:
    matches = ir_system.structured.query_xml_courses(outcome_keyword="asymptotic")
    assert "CS101" in {c["course_code"] for c in matches}


def test_cross_modal_h1_and_numeric_filters(ir_system: SmartEdUIRSystem) -> None:
    eq = json.loads((DATA_DIR / "evaluation" / "eval_queries.json").read_text(encoding="utf-8"))
    h1 = next(q for q in eq["hybrid_queries"] if q["query_id"] == "H1")
    assert h1["filters"] == {"standing": "Academic Probation"}

    filtered = ir_system.search(
        "advising intervention",
        mode="hybrid",
        filters={"max_gpa": 2.5, "max_attendance": 0.75},
        top_k=5,
    )
    for item in filtered["results"]:
        assert item["metadata"]["student_gpa"] <= 2.5
        assert item["metadata"]["student_attendance"] <= 0.75

    cmp_res = ir_system.compare_methods("plagiarism unattributed", top_k=3)
    assert set(cmp_res["methods"].keys()) == {"boolean", "tfidf", "bm25", "semantic", "hybrid"}


def test_fastapi_profile_benchmark_and_error_codes() -> None:
    from fastapi.testclient import TestClient
    from src.app import app

    client = TestClient(app)
    r_prof = client.get("/api/student/STU-1001")
    assert r_prof.status_code == 200
    assert r_prof.json()["student"]["student_id"] == "STU-1001"

    r_404 = client.get("/api/student/STU-9999")
    assert r_404.status_code == 404

    r_400 = client.post("/api/search", json={"query": "bm25", "mode": "invalid_mode", "top_k": 5})
    assert r_400.status_code == 400

    r_bm = client.get("/api/benchmark")
    assert r_bm.status_code == 200
    assert "scalability_benchmark" in r_bm.json()

    r_slides = client.get("/slides", follow_redirects=True)
    assert r_slides.status_code == 200
    assert "SmartEdU Academic Information Retrieval System" in r_slides.text

    r_fig = client.get("/figures/fig1_system_architecture.png")
    assert r_fig.status_code == 200


def test_passage_chunking_maxp_long_document(ir_system: SmartEdUIRSystem) -> None:
    from src.ingestion import UnifiedDocument, parse_pdf_file
    from src.semantic_engine import SemanticEngine

    filler = " ".join(["Routine institutional scheduling and semester calendar administration notes."] * 130)
    tail = "Conclusion: Zero-noise extrapolation for quantum error mitigation in superconducting qubits."
    docs = [
        UnifiedDocument(doc_id="D-SHORT", source_modality="unstructured", doc_type="PDF Report", title="Admin 1", body=filler),
        UnifiedDocument(doc_id="D-LONG", source_modality="unstructured", doc_type="PDF Report", title="Admin 2", body=f"{filler} {tail}"),
    ]
    eng = object.__new__(SemanticEngine)
    eng.model_name = ir_system.semantic_engine.model_name
    eng.cache_dir = None
    eng.chunk_words = 180
    eng.chunk_overlap = 40
    eng.model = ir_system.semantic_engine.model
    eng.doc_ids = []
    eng.chunk_doc_ids = []
    eng.index = None
    eng.dimension = ir_system.semantic_engine.dimension
    eng.build(docs, use_cache=False)

    assert len(eng.chunk_doc_ids) > 4
    hits = eng.search("quantum error mitigation superconducting qubits", top_k=2)
    assert hits[0][0] == "D-LONG"

    report_pdf = COURSEWORK_DIR / "COMP1859_SmartEdU_IR_Report.pdf"
    if report_pdf.exists():
        text, pages = parse_pdf_file(report_pdf)
        chunks = SemanticEngine._chunk_text(text, chunk_words=180, overlap=40)
        assert pages >= 10
        assert len(chunks) > 10


def test_strict_boolean_vs_fallback_and_classifier_ablation(ir_system: SmartEdUIRSystem) -> None:
    paraphrased = "disciplinary inquiry for presenting borrowed internet prose without scholarly attribution"
    strict_hits = ir_system.boolean_index.search(paraphrased, top_k=20, fallback_or=False)
    fallback_hits = ir_system.boolean_index.search(paraphrased, top_k=20, fallback_or=True)
    assert len(strict_hits) == 0
    assert len(fallback_hits) > 0

    abl = ir_system.classifier.evaluate_body_only_ablation(ir_system.unstructured_docs)
    for model_name in ("Linear SVM", "Multinomial Naive Bayes"):
        assert 0.0 <= abl["models"][model_name]["accuracy"] <= 1.0
        assert 0.0 <= abl["models"][model_name]["macro_f1"] <= 1.0


def test_rrf_parameter_variants(ir_system: SmartEdUIRSystem) -> None:
    resp = ir_system.search("plagiarism citation", mode="hybrid", top_k=5, rrf_k=60, bm25_weight=0.5, semantic_weight=0.5)
    assert resp["total_returned"] == 5


def test_real_pdf_stress_ingestion_and_ocr_flag(ir_system: SmartEdUIRSystem) -> None:
    from src.ingestion import UnifiedDocument, parse_pdf_file
    from src.semantic_engine import SemanticEngine

    real_dir = DATA_DIR / "real_stress_pdfs"
    if not real_dir.exists():
        pytest.skip("Optional gitignored real stress PDFs not present")

    scan_text, scan_pages = parse_pdf_file(real_dir / "real_scan_ocr.pdf")
    assert scan_pages == 15
    assert len(scan_text.split()) == 0

    cv_text, _ = parse_pdf_file(real_dir / "real_cv.pdf")
    dsa_text, _ = parse_pdf_file(real_dir / "real_dsa.pdf")
    docs = [
        UnifiedDocument(doc_id="REAL-CV", source_modality="unstructured", doc_type="PDF Report", title="CV Report", body=cv_text),
        UnifiedDocument(doc_id="REAL-DSA", source_modality="unstructured", doc_type="PDF Report", title="DSA Report", body=dsa_text),
    ]
    eng = object.__new__(SemanticEngine)
    eng.model_name = ir_system.semantic_engine.model_name
    eng.cache_dir = None
    eng.chunk_words = 180
    eng.chunk_overlap = 40
    eng.model = ir_system.semantic_engine.model
    eng.doc_ids = []
    eng.chunk_doc_ids = []
    eng.index = None
    eng.dimension = ir_system.semantic_engine.dimension
    eng.build(docs, use_cache=False)

    assert len(eng.chunk_doc_ids) > 60
    hits = eng.search("spatial latitude longitude bucketing to avoid quadratic pairwise hotel similarity checks", top_k=2)
    assert hits[0][0] == "REAL-DSA"
