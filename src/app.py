"""
FastAPI Web Portal for the SmartEdU Academic Information Retrieval System.

Provides REST endpoints for unified search, method comparison, structured SQL/XML
exploration, 360-degree student profiles, and live evaluation analytics.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from .hybrid_engine import SmartEdUIRSystem

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = Path(__file__).resolve().parent / "static"
FIGURES_DIR = BASE_DIR / "figures"
PRESENTATION_DIR = BASE_DIR / "presentation"
BENCHMARK_PATH = BASE_DIR / "data" / "evaluation" / "benchmark_results.json"

app = FastAPI(
    title="SmartEdU Academic Information Retrieval Portal",
    description="Unified Hybrid IR System across SQLite SIS, XML Catalog, and Unstructured Academic Documents.",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://127.0.0.1:8000", "http://localhost:8000", "null"],
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
app.mount("/figures", StaticFiles(directory=str(FIGURES_DIR)), name="figures")
app.mount("/presentation", StaticFiles(directory=str(PRESENTATION_DIR)), name="presentation")

_ir_system: SmartEdUIRSystem | None = None


def get_system() -> SmartEdUIRSystem:
    global _ir_system
    if _ir_system is None:
        _ir_system = SmartEdUIRSystem(
            data_dir=BASE_DIR / "data",
            include_structured_in_unified=False,
            use_faiss_cache=True,
        )
    return _ir_system


class SearchFilters(BaseModel):
    doc_type: str | None = None
    department: str | None = None
    term: str | None = None
    standing: str | None = None
    course_code: str | None = None
    max_gpa: float | None = None
    max_attendance: float | None = None


class SearchRequest(BaseModel):
    query: str = Field(..., min_length=1)
    mode: str = Field(default="hybrid")
    top_k: int = Field(default=10, ge=1, le=50)
    filters: SearchFilters | None = None


class CompareRequest(BaseModel):
    query: str = Field(..., min_length=1)
    top_k: int = Field(default=5, ge=1, le=20)
    filters: SearchFilters | None = None


@app.get("/")
def serve_home() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.get("/slides")
def serve_slides() -> RedirectResponse:
    return RedirectResponse(url="/presentation/SmartEdU_IR_Slides.html")


@app.get("/api/stats")
def api_stats() -> dict[str, Any]:
    return get_system().get_corpus_stats()


@app.post("/api/search")
def api_search(req: SearchRequest) -> dict[str, Any]:
    filters = req.filters.model_dump(exclude_none=True) if req.filters else None
    try:
        return get_system().search(query=req.query, mode=req.mode, filters=filters, top_k=req.top_k)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/compare")
def api_compare(req: CompareRequest) -> dict[str, Any]:
    filters = req.filters.model_dump(exclude_none=True) if req.filters else None
    return get_system().compare_methods(query=req.query, filters=filters, top_k=req.top_k)


@app.get("/api/students")
def api_students(
    department: str | None = Query(default=None),
    standing: str | None = Query(default=None),
    min_gpa: float | None = Query(default=None),
    max_gpa: float | None = Query(default=None),
    max_attendance: float | None = Query(default=None),
    course_code: str | None = Query(default=None),
    keyword: str | None = Query(default=None),
) -> dict[str, Any]:
    rows = get_system().structured.search_students(
        department=department or None,
        standing=standing or None,
        min_gpa=min_gpa,
        max_gpa=max_gpa,
        max_attendance=max_attendance,
        course_code=course_code or None,
        keyword=keyword or None,
    )
    return {"count": len(rows), "students": rows}


@app.get("/api/student/{student_id}")
def api_student_profile(student_id: str) -> dict[str, Any]:
    sys = get_system()
    profile = sys.structured.get_student_academic_profile(student_id)
    if not profile:
        raise HTTPException(status_code=404, detail=f"Student {student_id} not found.")
    linked_docs = [
        {
            "doc_id": d.doc_id,
            "doc_type": d.doc_type,
            "title": d.title,
            "course_code": d.linked_course_code,
            "file_path": d.file_path,
            "snippet": d.body[:220] + ("..." if len(d.body) > 220 else ""),
        }
        for d in sys.unstructured_docs
        if d.linked_student_id == student_id
    ]
    profile["linked_documents"] = linked_docs
    return profile


@app.get("/api/xml/courses")
def api_xml_courses(
    department: str | None = Query(default=None),
    credits: int | None = Query(default=None),
    prereq_code: str | None = Query(default=None),
    outcome_keyword: str | None = Query(default=None),
) -> dict[str, Any]:
    courses = get_system().structured.query_xml_courses(
        department=department or None,
        credits=credits,
        prereq_code=prereq_code or None,
        outcome_keyword=outcome_keyword or None,
    )
    return {"count": len(courses), "courses": courses}


@app.get("/api/benchmark")
def api_benchmark() -> dict[str, Any]:
    if not BENCHMARK_PATH.exists():
        raise HTTPException(status_code=404, detail="Benchmark results not yet generated.")
    return json.loads(BENCHMARK_PATH.read_text(encoding="utf-8"))
