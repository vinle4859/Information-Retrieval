"""
Multi-format document ingestion and cross-modal entity-linking layer.

Parses real files on disk (.pdf via PyMuPDF, .docx via python-docx, .eml via email stdlib,
.txt via UTF-8) and enriches each UnifiedDocument with live SQLite student attributes.
"""

from __future__ import annotations

import email
import email.policy
import json
import sqlite3
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF
from docx import Document as DocxDocument

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_DATA_DIR = BASE_DIR / "data"


@dataclass
class UnifiedDocument:
    """Canonical representation of an indexed academic item across modalities."""

    doc_id: str
    source_modality: str  # "unstructured" | "structured_sql" | "semi_structured_xml"
    doc_type: str  # "PDF Report" | "Assignment" | "Advising Email" | "Course Feedback" | "Student Profile" | "Course XML"
    title: str
    body: str
    file_path: str = ""
    linked_student_id: str | None = None
    linked_course_code: str | None = None
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def searchable_text(self) -> str:
        """Combined text representation used by dense and lexical encoders."""
        meta_bits = [
            self.doc_id,
            self.doc_type,
            self.linked_student_id or "",
            self.linked_course_code or "",
            str(self.metadata.get("department", "")),
            str(self.metadata.get("standing", "")),
            str(self.metadata.get("term", "")),
        ]
        return f"{self.title}\n{' '.join(b for b in meta_bits if b)}\n{self.body}"


def parse_pdf_file(path: Path) -> tuple[str, int]:
    """Extract plain text and page count from a PDF using PyMuPDF."""
    text_parts: list[str] = []
    with fitz.open(path) as pdf:
        page_count = len(pdf)
        for page in pdf:
            text_parts.append(page.get_text("text", sort=True))
    return "\n".join(text_parts).strip(), page_count


def parse_docx_file(path: Path) -> str:
    """Extract paragraphs and table cells from a Word .docx file."""
    doc = DocxDocument(str(path))
    parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            row_txt = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_txt:
                parts.append(row_txt)
    return "\n".join(parts)


def parse_eml_file(path: Path) -> tuple[str, dict[str, str]]:
    """Extract headers and plain-text body from an RFC-5322 .eml file."""
    raw = path.read_bytes()
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    headers = {
        "from": str(msg.get("From", "")),
        "to": str(msg.get("To", "")),
        "subject": str(msg.get("Subject", "")),
        "date": str(msg.get("Date", "")),
    }
    body_part = msg.get_body(preferencelist=("plain", "html"))
    body = body_part.get_content() if body_part is not None else str(msg.get_payload())
    full_text = f"Subject: {headers['subject']}\nFrom: {headers['from']}\nTo: {headers['to']}\n\n{body.strip()}"
    return full_text, headers


def parse_txt_file(path: Path) -> str:
    """Read a UTF-8 plain-text feedback or advisor note."""
    return path.read_text(encoding="utf-8").strip()


class DocumentIngestor:
    """Ingests unstructured documents, SQLite student profiles, and XML courses."""

    def __init__(self, data_dir: Path | str | None = None) -> None:
        self.data_dir = Path(data_dir) if data_dir else DEFAULT_DATA_DIR
        self.base_dir = self.data_dir.parent
        self.db_path = self.data_dir / "structured" / "smartedu.db"
        self.xml_path = self.data_dir / "structured" / "courses_catalog.xml"
        self.manifest_path = self.data_dir / "unstructured" / "manifest.json"

    def _load_student_context_map(self) -> dict[str, dict[str, Any]]:
        """Load student GPA, standing, and mean attendance from SQLite for entity linking."""
        if not self.db_path.exists():
            return {}
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            """
            SELECT s.*, COALESCE(AVG(a.attendance_rate), 1.0) AS avg_attendance
            FROM students s
            LEFT JOIN attendance a ON s.student_id = a.student_id
            GROUP BY s.student_id
            """
        ).fetchall()
        conn.close()
        return {
            r["student_id"]: {
                "student_id": r["student_id"],
                "full_name": r["full_name"],
                "email": r["email"],
                "department": r["department"],
                "year_level": r["year_level"],
                "gpa": round(float(r["gpa"]), 2),
                "standing": r["standing"],
                "advisor_name": r["advisor_name"],
                "enrollment_term": r["enrollment_term"],
                "avg_attendance": round(float(r["avg_attendance"]), 3),
            }
            for r in rows
        }

    def ingest_unstructured(self, classifier: Any | None = None) -> list[UnifiedDocument]:
        """Parse all unstructured files listed in manifest.json and link student records.

        When an entry lacks ``doc_type`` and a fitted ``classifier`` is provided,
        the classifier predicts the document category automatically from extracted text.
        """
        manifest = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        student_map = self._load_student_context_map()
        docs: list[UnifiedDocument] = []

        for entry in manifest:
            rel_path = entry["file_path"]
            abs_path = self.base_dir / rel_path
            ext = abs_path.suffix.lower()
            extra_meta: dict[str, Any] = {}

            if ext == ".pdf":
                body, pages = parse_pdf_file(abs_path)
                extra_meta["page_count"] = pages
            elif ext == ".docx":
                body = parse_docx_file(abs_path)
            elif ext == ".eml":
                body, headers = parse_eml_file(abs_path)
                extra_meta.update(headers)
            elif ext == ".txt":
                body = parse_txt_file(abs_path)
            else:
                raise ValueError(f"Unsupported file extension for ingestion: {ext}")

            sid = entry.get("student_id")
            stu_ctx = student_map.get(sid, {}) if sid else {}
            meta = {
                "department": entry.get("department", stu_ctx.get("department", "")),
                "term": entry.get("term", ""),
                "author": entry.get("author", ""),
                "standing": stu_ctx.get("standing", ""),
                "student_gpa": stu_ctx.get("gpa"),
                "student_attendance": stu_ctx.get("avg_attendance"),
                "student_name": stu_ctx.get("full_name", ""),
                "topic_tags": entry.get("topic_tags", []),
                **extra_meta,
            }

            doc_type = entry.get("doc_type", "")
            if not doc_type and classifier is not None:
                doc_type = classifier.predict(f"{entry.get('title', '')} {body}")

            docs.append(
                UnifiedDocument(
                    doc_id=entry["doc_id"],
                    source_modality="unstructured",
                    doc_type=doc_type,
                    title=entry["title"],
                    body=body,
                    file_path=rel_path,
                    linked_student_id=sid,
                    linked_course_code=entry.get("course_code"),
                    metadata=meta,
                )
            )
        return docs

    def ingest_structured_projections(self) -> list[UnifiedDocument]:
        """Project SQLite student records and XML courses into searchable UnifiedDocuments."""
        docs: list[UnifiedDocument] = []
        student_map = self._load_student_context_map()
        for sid, s in student_map.items():
            body = (
                f"Student Profile {sid}: {s['full_name']} ({s['email']}). "
                f"Department: {s['department']}, Year {s['year_level']}, Term: {s['enrollment_term']}. "
                f"Cumulative GPA: {s['gpa']:.2f}, Academic Standing: {s['standing']}, "
                f"Average Attendance: {s['avg_attendance'] * 100:.1f}%, Advisor: {s['advisor_name']}."
            )
            docs.append(
                UnifiedDocument(
                    doc_id=sid,
                    source_modality="structured_sql",
                    doc_type="Student Profile",
                    title=f"{s['full_name']} ({sid}) — {s['standing']}",
                    body=body,
                    linked_student_id=sid,
                    metadata={
                        "department": s["department"],
                        "term": s["enrollment_term"],
                        "standing": s["standing"],
                        "student_gpa": s["gpa"],
                        "student_attendance": s["avg_attendance"],
                        "student_name": s["full_name"],
                    },
                )
            )

        if self.xml_path.exists():
            root = ET.parse(self.xml_path).getroot()
            for course_el in root.findall(".//course"):
                code = course_el.get("code", "")
                dept = course_el.get("department", "")
                title = course_el.findtext("title", "")
                instructor = course_el.findtext("instructor", "")
                credits = course_el.findtext("credits", "")
                term = course_el.findtext("term", "")
                summary = course_el.findtext("syllabus_summary", "")
                prereqs = [p.text for p in course_el.findall("./prerequisites/prereq") if p.text]
                outcomes = [o.text for o in course_el.findall("./learning_outcomes/outcome") if o.text]
                body = (
                    f"Course {code}: {title}. Department: {dept}. Instructor: {instructor}. "
                    f"Credits: {credits}. Term: {term}. Prerequisites: {', '.join(prereqs) or 'None'}. "
                    f"Outcomes: {' '.join(outcomes)} Summary: {summary}"
                )
                docs.append(
                    UnifiedDocument(
                        doc_id=f"XML-{code}",
                        source_modality="semi_structured_xml",
                        doc_type="Course XML",
                        title=f"{code}: {title}",
                        body=body,
                        linked_course_code=code,
                        metadata={
                            "department": dept,
                            "term": term,
                            "instructor": instructor,
                            "credits": int(credits) if credits.isdigit() else 15,
                            "prerequisites": prereqs,
                        },
                    )
                )
        return docs
