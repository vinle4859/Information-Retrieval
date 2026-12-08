# SmartEdU Academic Information Retrieval System (COMP 1859)

A polyglot, hybrid Academic Information Retrieval (IR) prototype unifying SmartEdU College's relational Student Information System (`SQLite 3`), hierarchical XML course catalog (`courses_catalog.xml`), and multi-format unstructured documents (`.pdf`, `.docx`, `.eml`, `.txt`).

## Architecture Highlights
- **Structured Retrieval:** Parameterized SQLite queries (7 B-tree indexes) + `lxml.etree` XPath 1.0 course catalog predicates (`1.0000` F1, `4.12 ms` mean latency).
- **Lexical Retrieval:** Custom Boolean Inverted Index (`AND`/`OR`/`NOT`, OR fallback for operator-free queries, identifier-preserving tokenization), sublinear TF-IDF Vector Space Model (`(1,2)`-grams), and field-boosted Okapi BM25 (`k1=1.5`, `b=0.75`; Title `2.0×`, Meta `1.5×`, Body `1.0×`).
- **Dense Semantic & Hybrid Fusion:** `sentence-transformers/all-MiniLM-L6-v2` (384-d L2-normalized embeddings) over 180-word sliding-window passages (40-word overlap) with MaxP document aggregation in `FAISS IndexFlatIP`, fused with BM25 via weighted Reciprocal Rank Fusion (`k=20`, `0.60` BM25 + `0.40` Semantic + `+0.004`/`+0.0015` exact student/course tie-breaker).
- **ML Auto-Classification:** Linear SVM (`LinearSVC`) vs. Multinomial Naive Bayes benchmarked via 5-fold stratified cross-validation (`98.75%` Macro-F1, full text and body-only ablation).
- **Web Portal & Live Slides:** FastAPI portal (`/` — `Unified Search`, `Structured SIS & XML`, `Method Comparison`, `Evaluation Analytics`) and interactive presentation deck (`/slides`) with embedded live demos on Slides 6–7.

## Empirical Results Summary

| Benchmark Suite | Key Metrics | Latency |
| :--- | :--- | :--- |
| **Structured (`S1–S10`)** | Precision `1.0000`, Recall `1.0000`, F1 `1.0000` | `4.12 ms` mean (`0.10 ms` XML, `5.84 ms` SQL) |
| **Unstructured Hybrid RRF (`U1–U12`)** | `MAP 0.9274`, `MRR 1.0000`, `NDCG@5 0.9719`, `P@5 0.9667`, `R@10 0.8069` | `16.21 ms` mean |
| **Cross-Modal Hybrid RRF (`H1–H8`)** | `MAP 0.9604`, `NDCG@5 0.9393`, `P@5 0.9750` | `15.79 ms` mean |
| **10× Scalability (`800` docs)** | Cloned corpus stress test (`80` → `800` docs) | `14.44 ms` Hybrid RRF median |
| **Real 260-Page PDF Stress Test** | 6 multi-page PDFs (local gitignored fixtures) + 1 15-page image-only PDF (`0` words, OCR flag): MaxP lifts `Hit@1` `0.50 → 1.00`, `MRR` `0.67 → 1.00` | `13.88 ms` MaxP median (`14.14 ms` Hybrid) |
| **Automated Test Suite** | `20 / 20` `pytest` unit & FastAPI integration checks passing | — |

## Repository Structure

```text
Coursework/
├── src/            # Corpus generator, ingestion, preprocessing, SQL/XML, Boolean, TF-IDF/BM25, FAISS, SVM, RRF, evaluate, FastAPI app
├── tests/          # test_ir_system.py (20 unit and FastAPI integration tests)
├── scripts/        # generate_charts.py, capture_screenshots.py, render_slides.py, build_report_docx.py
├── data/           # structured/ (smartedu.db, courses_catalog.xml), unstructured/, evaluation/
├── figures/        # 7 evaluation charts + 5 Playwright UI screenshots
└── presentation/   # SmartEdU_IR_Slides.html, SmartEdU_IR_Slides.pdf, Screencast_Script_5to7min.md
```

## Setup & Reproducibility (Run inside `Coursework/`)
> **First-Run Prerequisites:** Install Python dependencies (`pip install -r requirements.txt`) and Playwright Chromium (`playwright install chromium` for screenshot/slide scripts). On a fresh machine, `SemanticEngine` loads `sentence-transformers/all-MiniLM-L6-v2` from the local HuggingFace cache (`local_files_only=True`) and requires internet access on the first run to populate that cache.

```powershell
# 0. Install dependencies (one-time setup)
pip install -r requirements.txt
playwright install chromium

# 1. Regenerate deterministic corpus (120 students, 16 courses, 80 docs, 30 eval queries)
python -m src.generate_corpus

# 2. Run 30-query benchmark, ablations, and 1x-10x scalability test
python -m src.evaluate

# 3. Run automated unit & FastAPI integration test suite
python -m pytest -v tests/test_ir_system.py

# 4. Launch the FastAPI portal (http://127.0.0.1:8000/) and live-demo slides (http://127.0.0.1:8000/slides)
python -m uvicorn src.app:app --port 8000

# 5. Regenerate figures, UI screenshots, PDF slides, and .docx report
python scripts/generate_charts.py
python scripts/capture_screenshots.py
python scripts/render_slides.py
python scripts/build_report_docx.py
```
