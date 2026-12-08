"""
Deterministic synthetic corpus generator for the SmartEdU Academic IR System.

Generates:
1. Structured SQLite database (students, courses, enrollments, attendance).
2. Semi-structured XML course catalog (courses_catalog.xml).
3. Unstructured multi-format corpus (20 PDF, 20 DOCX, 20 EML, 20 TXT) linked to DB entities.
4. Ground-truth manifest and 30-query benchmark suite (S1-S10, U1-U12, H1-H8).
"""

from __future__ import annotations

import json
import os
import random
import sqlite3
import xml.etree.ElementTree as ET
from email.message import EmailMessage
from pathlib import Path
from typing import Any

from docx import Document as DocxDocument
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

SEED = 42
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
STRUCTURED_DIR = DATA_DIR / "structured"
UNSTRUCTURED_DIR = DATA_DIR / "unstructured"
EVAL_DIR = DATA_DIR / "evaluation"

DEPARTMENTS = [
    "Computer Science",
    "Data Analytics",
    "Information Systems",
    "Software Engineering",
]

FIRST_NAMES = [
    "Elena", "Marcus", "Priya", "Daniel", "Sofia", "Liam", "Aisha", "Noah",
    "Chloe", "Ethan", "Maya", "Lucas", "Zara", "Owen", "Nadia", "Caleb",
    "Hannah", "Julian", "Amara", "Ryan", "Leila", "Isaac", "Tessa", "Victor",
]

LAST_NAMES = [
    "Vance", "Patel", "Chen", "Okafor", "Rodriguez", "Kim", "Bennett", "Hassan",
    "Morales", "Brooks", "Sato", "Gallagher", "Nguyen", "Foster", "Alvarez",
    "Kowalski", "Singh", "Mercer", "Lin", "Delgado", "Wright", "Shah", "Turner", "Bhatia",
]

ADVISORS = [
    "Dr. Evelyn Harper",
    "Prof. Samuel Chen",
    "Dr. Nadia Al-Mansoor",
    "Prof. Gregory Vance",
    "Dr. Clara Lindqvist",
    "Dr. Marcus Sterling",
]

COURSES_DATA = [
    {
        "code": "CS101", "title": "Foundations of Computer Science", "department": "Computer Science",
        "credits": 15, "instructor": "Dr. Evelyn Harper", "term": "Fall 2025", "capacity": 60,
        "prereqs": [],
        "outcomes": [
            ("LO1", "Design modular algorithms using structured control flow and recursion."),
            ("LO2", "Analyze time and space complexity using asymptotic notation."),
        ],
        "assessments": [("Midterm Exam", "30%"), ("Programming Labs", "40%"), ("Final Exam", "30%")],
        "summary": "Introduces algorithmic problem solving, Python programming, recursion, and asymptotic complexity analysis.",
    },
    {
        "code": "CS204", "title": "Data Structures and Algorithms", "department": "Computer Science",
        "credits": 15, "instructor": "Prof. Samuel Chen", "term": "Spring 2026", "capacity": 55,
        "prereqs": ["CS101"],
        "outcomes": [
            ("LO1", "Implement balanced search trees, hash tables, and priority queues."),
            ("LO2", "Apply graph traversal and shortest-path algorithms to real datasets."),
        ],
        "assessments": [("Coursework Project", "45%"), ("Midterm Exam", "25%"), ("Final Exam", "30%")],
        "summary": "Covers trees, heaps, hash maps, graph algorithms, and memory-efficient data organization.",
    },
    {
        "code": "CS301", "title": "Information Retrieval and Search Engines", "department": "Computer Science",
        "credits": 15, "instructor": "Dr. Evelyn Harper", "term": "Fall 2025", "capacity": 45,
        "prereqs": ["CS204"],
        "outcomes": [
            ("LO1", "Construct inverted indexes, TF-IDF vector spaces, and Okapi BM25 rankers."),
            ("LO2", "Evaluate retrieval effectiveness using MAP, MRR, and NDCG metrics."),
        ],
        "assessments": [("IR Prototype Coursework", "50%"), ("Midterm Quiz", "20%"), ("Final Report", "30%")],
        "summary": "Examines Boolean retrieval, inverted indexing, BM25 ranking, dense semantic embeddings, and IR evaluation.",
    },
    {
        "code": "CS405", "title": "Natural Language Processing", "department": "Computer Science",
        "credits": 15, "instructor": "Dr. Nadia Al-Mansoor", "term": "Spring 2026", "capacity": 40,
        "prereqs": ["CS204", "CS301"],
        "outcomes": [
            ("LO1", "Build transformer-based text classification and semantic similarity pipelines."),
            ("LO2", "Evaluate neural language models for domain-specific document retrieval."),
        ],
        "assessments": [("Research Implementation", "50%"), ("Paper Critique", "20%"), ("Final Exam", "30%")],
        "summary": "Explores tokenization, pretrained language encoders, dense retrieval, and retrieval-augmented generation.",
    },
    {
        "code": "DA102", "title": "Statistical Foundations for Data Analytics", "department": "Data Analytics",
        "credits": 15, "instructor": "Prof. Gregory Vance", "term": "Fall 2025", "capacity": 65,
        "prereqs": [],
        "outcomes": [
            ("LO1", "Apply probability distributions and hypothesis testing to academic datasets."),
            ("LO2", "Communicate statistical uncertainty through reproducible visualizations."),
        ],
        "assessments": [("Lab Portfolio", "40%"), ("Midterm Exam", "30%"), ("Final Exam", "30%")],
        "summary": "Covers descriptive statistics, inferential testing, regression basics, and exploratory data analysis.",
    },
    {
        "code": "DA210", "title": "Database Systems and SQL Optimization", "department": "Data Analytics",
        "credits": 15, "instructor": "Dr. Clara Lindqvist", "term": "Spring 2026", "capacity": 50,
        "prereqs": ["DA102"],
        "outcomes": [
            ("LO1", "Normalize relational schemas to Third Normal Form and Boyce-Codd Normal Form."),
            ("LO2", "Optimize complex SQL queries using B-tree indexes and execution plans."),
        ],
        "assessments": [("Database Design Project", "45%"), ("SQL Practical", "25%"), ("Final Exam", "30%")],
        "summary": "Focuses on relational modeling, ACID transactions, B-tree indexing, and query execution optimization.",
    },
    {
        "code": "DA315", "title": "Machine Learning and Pattern Recognition", "department": "Data Analytics",
        "credits": 15, "instructor": "Prof. Gregory Vance", "term": "Fall 2025", "capacity": 45,
        "prereqs": ["DA102", "DA210"],
        "outcomes": [
            ("LO1", "Train and validate Naive Bayes, SVM, and ensemble classifiers with cross-validation."),
            ("LO2", "Diagnose bias-variance trade-offs using confusion matrices and ROC curves."),
        ],
        "assessments": [("ML Benchmark Study", "50%"), ("Midterm Exam", "20%"), ("Final Exam", "30%")],
        "summary": "Covers supervised and unsupervised learning, Support Vector Machines, feature engineering, and model validation.",
    },
    {
        "code": "DA420", "title": "Big Data Engineering and Cloud Pipelines", "department": "Data Analytics",
        "credits": 15, "instructor": "Dr. Clara Lindqvist", "term": "Spring 2026", "capacity": 35,
        "prereqs": ["DA210", "DA315"],
        "outcomes": [
            ("LO1", "Architect distributed ingestion pipelines for structured and unstructured records."),
            ("LO2", "Benchmark query latency and storage scalability across partitioned datasets."),
        ],
        "assessments": [("Pipeline Capstone", "55%"), ("Technical Memo", "15%"), ("Final Presentation", "30%")],
        "summary": "Examines polyglot persistence, distributed indexing, ETL orchestration, and cloud analytics.",
    },
    {
        "code": "IS105", "title": "Enterprise Information Systems", "department": "Information Systems",
        "credits": 15, "instructor": "Dr. Marcus Sterling", "term": "Fall 2025", "capacity": 60,
        "prereqs": [],
        "outcomes": [
            ("LO1", "Map organizational workflows to integrated student and enterprise databases."),
            ("LO2", "Assess data governance, privacy, and compliance risks in higher education."),
        ],
        "assessments": [("Case Study Report", "40%"), ("Midterm Exam", "30%"), ("Final Exam", "30%")],
        "summary": "Introduces enterprise data architecture, workflow integration, and academic information governance.",
    },
    {
        "code": "IS220", "title": "Semi-Structured Data and XML Technologies", "department": "Information Systems",
        "credits": 15, "instructor": "Dr. Nadia Al-Mansoor", "term": "Spring 2026", "capacity": 45,
        "prereqs": ["IS105"],
        "outcomes": [
            ("LO1", "Model hierarchical academic catalogs using XML schemas and namespaces."),
            ("LO2", "Extract targeted elements and attributes using XPath expressions."),
        ],
        "assessments": [("XML Retrieval Lab", "45%"), ("Schema Audit", "25%"), ("Final Exam", "30%")],
        "summary": "Covers XML document modeling, XPath querying, JSON-LD interoperability, and metadata standards.",
    },
    {
        "code": "IS310", "title": "Knowledge Management and Digital Libraries", "department": "Information Systems",
        "credits": 15, "instructor": "Dr. Marcus Sterling", "term": "Fall 2025", "capacity": 40,
        "prereqs": ["IS220"],
        "outcomes": [
            ("LO1", "Design taxonomy and metadata schemas for institutional document repositories."),
            ("LO2", "Evaluate faceted search interfaces for academic staff and students."),
        ],
        "assessments": [("Repository Prototype", "50%"), ("Literature Review", "20%"), ("Final Exam", "30%")],
        "summary": "Explores institutional repositories, metadata curation, faceted navigation, and digital preservation.",
    },
    {
        "code": "IS412", "title": "Information Governance and Academic Ethics", "department": "Information Systems",
        "credits": 15, "instructor": "Dr. Marcus Sterling", "term": "Spring 2026", "capacity": 35,
        "prereqs": ["IS310"],
        "outcomes": [
            ("LO1", "Implement role-based access control and FERPA-aligned data retention policies."),
            ("LO2", "Audit automated decision systems for fairness and transparency."),
        ],
        "assessments": [("Policy Audit", "45%"), ("Case Briefs", "25%"), ("Final Exam", "30%")],
        "summary": "Addresses data privacy, FERPA/GDPR compliance, audit logging, and ethical AI deployment.",
    },
    {
        "code": "SE104", "title": "Software Engineering Principles", "department": "Software Engineering",
        "credits": 15, "instructor": "Prof. Samuel Chen", "term": "Fall 2025", "capacity": 60,
        "prereqs": [],
        "outcomes": [
            ("LO1", "Apply version control, modular design, and automated unit testing."),
            ("LO2", "Write clear technical specifications and API documentation."),
        ],
        "assessments": [("Team Sprint", "45%"), ("Testing Lab", "25%"), ("Final Exam", "30%")],
        "summary": "Introduces software lifecycle models, requirements engineering, pytest testing, and maintainability.",
    },
    {
        "code": "SE208", "title": "Web APIs and Microservice Architecture", "department": "Software Engineering",
        "credits": 15, "instructor": "Dr. Clara Lindqvist", "term": "Spring 2026", "capacity": 50,
        "prereqs": ["SE104"],
        "outcomes": [
            ("LO1", "Build RESTful APIs using FastAPI with typed request and response schemas."),
            ("LO2", "Design resilient service boundaries and integration test suites."),
        ],
        "assessments": [("API Service Project", "50%"), ("Design Review", "20%"), ("Final Exam", "30%")],
        "summary": "Covers REST API design, FastAPI, asynchronous I/O, OpenAPI documentation, and integration testing.",
    },
    {
        "code": "SE306", "title": "Human-Computer Interaction and Search UX", "department": "Software Engineering",
        "credits": 15, "instructor": "Prof. Samuel Chen", "term": "Fall 2025", "capacity": 45,
        "prereqs": ["SE208"],
        "outcomes": [
            ("LO1", "Design accessible search interfaces with query suggestions and snippet previews."),
            ("LO2", "Conduct usability evaluations of academic portal workflows."),
        ],
        "assessments": [("UX Prototype", "50%"), ("Usability Study", "20%"), ("Final Exam", "30%")],
        "summary": "Focuses on search user experience, faceted filtering UI, accessibility, and empirical usability testing.",
    },
    {
        "code": "SE402", "title": "Senior Capstone Research Project", "department": "Software Engineering",
        "credits": 30, "instructor": "Dr. Evelyn Harper", "term": "Spring 2026", "capacity": 35,
        "prereqs": ["SE306", "CS301"],
        "outcomes": [
            ("LO1", "Deliver an end-to-end evaluated software system addressing an institutional problem."),
            ("LO2", "Defend architectural trade-offs through technical writing and oral presentation."),
        ],
        "assessments": [("System Implementation", "50%"), ("Thesis Report", "35%"), ("Oral Defense", "15%")],
        "summary": "Culminating capstone integrating system architecture, empirical evaluation, and scholarly reporting.",
    },
]


def _letter_grade(score: float) -> str:
    if score >= 90:
        return "A"
    if score >= 85:
        return "A-"
    if score >= 80:
        return "B+"
    if score >= 75:
        return "B"
    if score >= 70:
        return "B-"
    if score >= 65:
        return "C+"
    if score >= 60:
        return "C"
    if score >= 50:
        return "D"
    return "F"


def _standing_from_gpa(gpa: float) -> str:
    if gpa >= 3.60:
        return "Dean's List"
    if gpa >= 2.40:
        return "Good Standing"
    if gpa >= 2.00:
        return "Academic Warning"
    return "Academic Probation"


def generate_sqlite_db(rng: random.Random) -> tuple[list[dict[str, Any]], dict[str, list[str]]]:
    """Create smartedu.db with 120 students, 16 courses, 480 enrollments, 960 attendance rows."""
    db_path = STRUCTURED_DIR / "smartedu.db"
    if db_path.exists():
        db_path.unlink()

    conn = sqlite3.connect(db_path)
    cur = conn.cursor()

    cur.executescript(
        """
        CREATE TABLE students (
            student_id TEXT PRIMARY KEY,
            full_name TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE,
            department TEXT NOT NULL,
            year_level INTEGER NOT NULL,
            gpa REAL NOT NULL,
            standing TEXT NOT NULL,
            advisor_name TEXT NOT NULL,
            enrollment_term TEXT NOT NULL
        );

        CREATE TABLE courses (
            course_code TEXT PRIMARY KEY,
            title TEXT NOT NULL,
            department TEXT NOT NULL,
            credits INTEGER NOT NULL,
            instructor TEXT NOT NULL,
            term TEXT NOT NULL,
            capacity INTEGER NOT NULL
        );

        CREATE TABLE enrollments (
            enrollment_id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT NOT NULL,
            course_code TEXT NOT NULL,
            term TEXT NOT NULL,
            midterm_score REAL NOT NULL,
            coursework_score REAL NOT NULL,
            final_score REAL NOT NULL,
            overall_score REAL NOT NULL,
            letter_grade TEXT NOT NULL,
            status TEXT NOT NULL,
            FOREIGN KEY (student_id) REFERENCES students(student_id),
            FOREIGN KEY (course_code) REFERENCES courses(course_code)
        );

        CREATE TABLE attendance (
            attendance_id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT NOT NULL,
            course_code TEXT NOT NULL,
            term TEXT NOT NULL,
            period TEXT NOT NULL,
            sessions_held INTEGER NOT NULL,
            sessions_attended INTEGER NOT NULL,
            attendance_rate REAL NOT NULL,
            unexcused_absences INTEGER NOT NULL,
            FOREIGN KEY (student_id) REFERENCES students(student_id),
            FOREIGN KEY (course_code) REFERENCES courses(course_code)
        );

        CREATE INDEX idx_students_dept ON students(department);
        CREATE INDEX idx_students_standing ON students(standing);
        CREATE INDEX idx_students_gpa ON students(gpa);
        CREATE INDEX idx_enrollments_student ON enrollments(student_id);
        CREATE INDEX idx_enrollments_course ON enrollments(course_code);
        CREATE INDEX idx_attendance_student ON attendance(student_id);
        CREATE INDEX idx_attendance_rate ON attendance(attendance_rate);
        """
    )

    for c in COURSES_DATA:
        cur.execute(
            "INSERT INTO courses VALUES (?, ?, ?, ?, ?, ?, ?)",
            (c["code"], c["title"], c["department"], c["credits"], c["instructor"], c["term"], c["capacity"]),
        )

    students: list[dict[str, Any]] = []
    student_courses: dict[str, list[str]] = {}
    used_names: set[str] = set()

    for i in range(1, 121):
        sid = f"STU-{1000 + i}"
        dept = DEPARTMENTS[(i - 1) % len(DEPARTMENTS)]
        year_level = ((i - 1) % 4) + 1
        # Ensure realistic spread across all 4 departments (coprime to 4)
        if i % 7 == 0:
            gpa = round(rng.uniform(1.62, 1.98), 2)
        elif i % 5 == 0:
            gpa = round(rng.uniform(2.00, 2.38), 2)
        elif (i + 1) % 5 == 0:
            gpa = round(rng.uniform(3.61, 3.99), 2)
        else:
            gpa = round(rng.uniform(2.45, 3.58), 2)

        standing = _standing_from_gpa(gpa)
        while True:
            fn = rng.choice(FIRST_NAMES).capitalize()
            ln = rng.choice(LAST_NAMES).capitalize()
            full_name = f"{fn} {ln}"
            if full_name not in used_names:
                used_names.add(full_name)
                break
        email = f"{fn.lower()}.{ln.lower()}.{1000 + i}@smartedu.edu"
        advisor = ADVISORS[(i - 1) % len(ADVISORS)]
        term = "Fall 2025" if i % 2 == 1 else "Spring 2026"

        student = {
            "student_id": sid,
            "full_name": full_name,
            "email": email,
            "department": dept,
            "year_level": year_level,
            "gpa": gpa,
            "standing": standing,
            "advisor_name": advisor,
            "enrollment_term": term,
        }
        students.append(student)
        cur.execute(
            "INSERT INTO students VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (sid, full_name, email, dept, year_level, gpa, standing, advisor, term),
        )

        # Pick 4 courses: 2-3 from own department, 1-2 electives
        dept_codes = [c["code"] for c in COURSES_DATA if c["department"] == dept]
        other_codes = [c["code"] for c in COURSES_DATA if c["department"] != dept]
        chosen = rng.sample(dept_codes, 3) + rng.sample(other_codes, 1)
        student_courses[sid] = chosen

        for code in chosen:
            course_obj = next(c for c in COURSES_DATA if c["code"] == code)
            base = 52.0 + (gpa - 1.6) * 18.0
            mid = round(min(99.0, max(35.0, base + rng.uniform(-10, 10))), 1)
            cw = round(min(99.0, max(38.0, base + rng.uniform(-8, 12))), 1)
            fin = round(min(99.0, max(35.0, base + rng.uniform(-11, 11))), 1)
            overall = round(0.25 * mid + 0.40 * cw + 0.35 * fin, 1)
            grade = _letter_grade(overall)
            status = "Completed" if overall >= 50.0 else "At Risk"
            cur.execute(
                """INSERT INTO enrollments
                (student_id, course_code, term, midterm_score, coursework_score, final_score, overall_score, letter_grade, status)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (sid, code, course_obj["term"], mid, cw, fin, overall, grade, status),
            )

            # 2 attendance periods per enrollment -> 960 total attendance records
            for period in ("Weeks 1-6", "Weeks 7-12"):
                held = 12
                if standing == "Academic Probation":
                    attended = rng.randint(5, 9)
                elif standing == "Academic Warning":
                    attended = rng.randint(7, 10)
                else:
                    attended = rng.randint(9, 12)
                rate = round(attended / held, 3)
                unexcused = max(0, held - attended - rng.randint(0, 1))
                cur.execute(
                    """INSERT INTO attendance
                    (student_id, course_code, term, period, sessions_held, sessions_attended, attendance_rate, unexcused_absences)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (sid, code, course_obj["term"], period, held, attended, rate, unexcused),
                )

    conn.commit()
    conn.close()
    return students, student_courses


def generate_xml_catalog() -> None:
    """Create courses_catalog.xml with rich hierarchical metadata."""
    root = ET.Element("catalog", {"institution": "SmartEdU College", "academic_year": "2025-2026"})
    for c in COURSES_DATA:
        course_el = ET.SubElement(root, "course", {"code": c["code"], "department": c["department"]})
        ET.SubElement(course_el, "title").text = c["title"]
        ET.SubElement(course_el, "instructor").text = c["instructor"]
        ET.SubElement(course_el, "credits").text = str(c["credits"])
        ET.SubElement(course_el, "term").text = c["term"]

        prereqs_el = ET.SubElement(course_el, "prerequisites")
        for p in c["prereqs"]:
            ET.SubElement(prereqs_el, "prereq").text = p

        outcomes_el = ET.SubElement(course_el, "learning_outcomes")
        for oid, otext in c["outcomes"]:
            ET.SubElement(outcomes_el, "outcome", {"id": oid}).text = otext

        assess_el = ET.SubElement(course_el, "assessments")
        for comp, weight in c["assessments"]:
            ET.SubElement(assess_el, "component", {"weight": weight}).text = comp

        ET.SubElement(course_el, "syllabus_summary").text = c["summary"]

    tree = ET.ElementTree(root)
    ET.indent(tree, space="  ")
    tree.write(STRUCTURED_DIR / "courses_catalog.xml", encoding="utf-8", xml_declaration=True)


def _write_pdf(path: Path, title: str, meta_lines: list[str], sections: list[tuple[str, str]]) -> None:
    styles = getSampleStyleSheet()
    story = [
        Paragraph(f"<b>{title}</b>", styles["Title"]),
        Spacer(1, 8),
    ]
    for m in meta_lines:
        story.append(Paragraph(m, styles["Normal"]))
    story.append(Spacer(1, 10))
    for heading, body in sections:
        story.append(Paragraph(f"<b>{heading}</b>", styles["Heading2"]))
        story.append(Spacer(1, 4))
        story.append(Paragraph(body, styles["Normal"]))
        story.append(Spacer(1, 8))
    doc = SimpleDocTemplate(str(path), pagesize=LETTER)
    doc.build(story)


def _write_docx(path: Path, title: str, meta_lines: list[str], sections: list[tuple[str, str]]) -> None:
    doc = DocxDocument()
    doc.add_heading(title, level=1)
    for m in meta_lines:
        doc.add_paragraph(m)
    for heading, body in sections:
        doc.add_heading(heading, level=2)
        doc.add_paragraph(body)
    doc.save(str(path))


def _write_eml(path: Path, sender: str, recipient: str, subject: str, date_str: str, body: str) -> None:
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = subject
    msg["Date"] = date_str
    msg.set_content(body)
    path.write_text(msg.as_string(), encoding="utf-8")


def generate_unstructured_corpus(
    rng: random.Random,
    students: list[dict[str, Any]],
    student_courses: dict[str, list[str]],
) -> list[dict[str, Any]]:
    """Generate 80 entity-linked unstructured documents (20 PDF, 20 DOCX, 20 EML, 20 TXT)."""
    # Clear old files if regenerating
    for sub in ("pdf_reports", "docx_assignments", "emails", "feedback_notes"):
        for f in (UNSTRUCTURED_DIR / sub).glob("*"):
            f.unlink()

    manifest: list[dict[str, Any]] = []

    probation_students = [s for s in students if s["standing"] == "Academic Probation"]
    warning_students = [s for s in students if s["standing"] == "Academic Warning"]
    strong_students = [s for s in students if s["standing"] in ("Dean's List", "Good Standing")]

    # Topic templates with rich lexical variety for realistic IR benchmarking
    # 1. 20 PDF Reports (Academic Integrity, Intervention, Retention, Curriculum Audit)
    pdf_specs = [
        # 5 Academic Integrity reports (varied vocabulary: plagiarism vs unattributed copying)
        ("academic_integrity", True, "Academic Integrity Committee Report: Citation Violation"),
        ("academic_integrity", False, "Committee Investigation: Unattributed Source Replication"),
        ("academic_integrity", False, "Disciplinary Panel Review: Improper Textual Borrowing"),
        ("academic_integrity", True, "Plagiarism Screening Summary and Turnitin Audit"),
        ("academic_integrity", False, "Academic Misconduct Inquiry: Uncredited Online Material"),
        # 5 Academic Intervention / Probation reports
        ("probation_advising", True, "Academic Intervention Report: Probation Recovery Plan"),
        ("probation_advising", False, "Retention Committee Case Review: Low Cumulative GPA"),
        ("probation_advising", True, "Early Alert Intervention Summary for At-Risk Undergraduate"),
        ("probation_advising", False, "Student Progress Audit: Mandatory Tutoring Referral"),
        ("probation_advising", False, "Academic Standing Review: Semester Recovery Milestones"),
        # 5 Chronic Absenteeism reports
        ("chronic_absenteeism", True, "Attendance Compliance Report: Excessive Unexcused Absences"),
        ("chronic_absenteeism", False, "Seminar Participation Review: Repeated Class Non-Attendance"),
        ("chronic_absenteeism", False, "Laboratory Engagement Audit: Missed Practical Sessions"),
        ("chronic_absenteeism", True, "Student Attendance Intervention: Chronic Absenteeism Notice"),
        ("chronic_absenteeism", False, "Cohort Participation Dossier: Persistent Morning Absence"),
        # 5 Curriculum & Lab Infrastructure Audit reports
        ("lab_infrastructure", True, "Departmental Infrastructure Audit: Laboratory Workstations"),
        ("lab_infrastructure", False, "Curriculum Quality Review: Computing Facilities and Grading"),
        ("lab_infrastructure", False, "Annual Resource Assessment: Hardware Aging and Software Access"),
        ("lab_infrastructure", True, "Teaching Environment Audit: Lab Equipment and Feedback Delays"),
        ("capstone_mentorship", True, "Capstone Supervision Audit: Senior Thesis Ethics and Methods"),
    ]

    for idx, (topic, use_explicit_kw, title_base) in enumerate(pdf_specs, start=1):
        doc_id = f"PDF-{idx:03d}"
        if topic in ("probation_advising", "chronic_absenteeism"):
            stu = probation_students[(idx - 1) % len(probation_students)]
        elif topic == "academic_integrity":
            stu = (warning_students + probation_students)[(idx - 1) % (len(warning_students) + len(probation_students))]
        else:
            stu = strong_students[(idx - 1) % len(strong_students)]
        course_code = student_courses[stu["student_id"]][0]
        course = next(c for c in COURSES_DATA if c["code"] == course_code)
        title = f"{title_base} ({stu['student_id']})"

        if topic == "academic_integrity":
            if use_explicit_kw:
                findings = (
                    f"During grading of {course_code} ({course['title']}), automated plagiarism detection flagged "
                    f"substantial overlap with external web repositories. Student {stu['full_name']} ({stu['student_id']}) "
                    f"submitted sections lacking quotation marks or bibliographic citations. Policy SEC-402 applies."
                )
                action = "Committee mandates an academic integrity workshop, zero credit on the affected submission, and formal warning."
            else:
                findings = (
                    f"A faculty panel examined {stu['full_name']} ({stu['student_id']}) regarding unattributed material "
                    f"copied directly from online technical blogs into the {course_code} report. Multiple paragraphs "
                    f"replicated external prose word-for-word without referencing the original authors."
                )
                action = "The Academic Affairs Board recorded a citation breach under Policy SEC-402 and assigned supervised revision."
        elif topic == "probation_advising":
            findings = (
                f"Student {stu['full_name']} ({stu['student_id']}) in {stu['department']} holds a cumulative GPA of "
                f"{stu['gpa']:.2f} ({stu['standing']}). Recent coursework in {course_code} indicates foundational gaps "
                f"in quantitative problem solving and inconsistent weekly study habits."
            )
            action = f"Advisor {stu['advisor_name']} established bi-weekly check-ins and mandatory peer tutoring."
        elif topic == "chronic_absenteeism":
            if use_explicit_kw:
                findings = (
                    f"Attendance logs for {stu['full_name']} ({stu['student_id']}) in {course_code} show attendance "
                    f"falling below 65% with multiple unexcused absences during Weeks 1-12."
                )
            else:
                findings = (
                    f"Instructor records for {stu['full_name']} ({stu['student_id']}) in {course_code} indicate the "
                    f"undergraduate repeatedly missed morning lectures and failed to show up for scheduled lab demonstrations."
                )
            action = "Student must meet with Academic Affairs within five business days to prevent course withdrawal."
        elif topic == "lab_infrastructure":
            if use_explicit_kw:
                findings = (
                    f"Faculty and students in {course['department']} reported outdated lab computers, insufficient RAM "
                    f"for container workloads, and slow coursework grading turnaround exceeding three weeks in {course_code}."
                )
            else:
                findings = (
                    f"An institutional review of {course['department']} facilities identified aging desktop workstations, "
                    f"delayed assessment feedback from teaching assistants, and intermittent database server timeouts during {course_code}."
                )
            action = "IT Services and Department Chairs scheduled hardware upgrades and automated grading rubrics for next term."
        else:
            findings = (
                f"Senior capstone supervision review for {stu['full_name']} ({stu['student_id']}) in {course_code} "
                f"confirmed ethical approval, reproducible experimental methodology, and regular mentor meetings."
            )
            action = "Approved for final thesis defense and institutional archive deposit."

        policy_map = {
            "academic_integrity": "SEC-402",
            "probation_advising": "ACAD-210",
            "chronic_absenteeism": "ATT-105",
            "lab_infrastructure": "INF-301",
            "capstone_mentorship": "CAP-490",
        }
        policy_ref = policy_map.get(topic, "ACAD-100")
        fname = f"{doc_id}_{stu['student_id']}_{course_code}.pdf"
        fpath = UNSTRUCTURED_DIR / "pdf_reports" / fname
        _write_pdf(
            fpath,
            title,
            [
                f"Document ID: {doc_id} | Policy Ref: {policy_ref} | Department: {stu['department']}",
                f"Student: {stu['full_name']} ({stu['student_id']}) | Course: {course_code} | Term: {course['term']}",
            ],
            [
                ("Committee Findings", findings),
                ("Recommended Action", action),
            ],
        )
        manifest.append({
            "doc_id": doc_id, "doc_type": "PDF Report", "file_path": str(fpath.relative_to(BASE_DIR)).replace("\\", "/"),
            "title": title, "student_id": stu["student_id"], "course_code": course_code,
            "department": stu["department"], "term": course["term"], "author": stu["advisor_name"],
            "topic_tags": [topic, "policy_sec_402" if topic == "academic_integrity" else topic],
        })

    # 2. 20 DOCX Assignments (Database Indexing, Neural Retrieval, Software Architecture, Capstone)
    docx_specs = [
        ("database_indexing", "Database Indexing and B-Tree Query Optimization Report"),
        ("database_indexing", "Relational Schema Normalization and SQL Execution Plan Analysis"),
        ("database_indexing", "Comparative Study of Clustered vs Non-Clustered SQL Indexes"),
        ("database_indexing", "Transaction Isolation and Query Latency Tuning in SQLite"),
        ("database_indexing", "Designing High-Throughput Academic Database Schemas"),
        ("neural_retrieval", "Dense Passage Retrieval Using Sentence Transformers and FAISS"),
        ("neural_retrieval", "Bridging Vocabulary Mismatch with Semantic Embeddings in IR"),
        ("neural_retrieval", "Hybrid Reciprocal Rank Fusion Combining BM25 and MiniLM"),
        ("neural_retrieval", "Evaluating Neural Language Encoders on Academic Document Search"),
        ("neural_retrieval", "Cross-Modal Retrieval Architecture for Educational Repositories"),
        ("capstone_mentorship", "Senior Capstone Proposal: Unified Campus Knowledge Portal"),
        ("capstone_mentorship", "Capstone Methodology: Automated Document Classification with SVM"),
        ("capstone_mentorship", "Research Design: Fair Evaluation of Polyglot IR Systems"),
        ("capstone_mentorship", "Thesis Draft: Privacy-Preserving Academic Analytics"),
        ("capstone_mentorship", "Capstone Evaluation: Usability Testing of Faceted Search"),
        ("academic_integrity", "Ethics Essay: Citation Standards and Originality in Computing"),
        ("database_indexing", "Coursework Lab: Indexing Millions of Enrollment Records"),
        ("neural_retrieval", "NLP Lab Report: Cosine Similarity vs Okapi BM25 Ranking"),
        ("capstone_mentorship", "Capstone Progress Report: Sprint 3 Integration Benchmarks"),
        ("neural_retrieval", "Information Retrieval Assignment: Inverted Index Compression"),
    ]

    for idx, (topic, title_base) in enumerate(docx_specs, start=1):
        doc_id = f"DOCX-{idx:03d}"
        stu = strong_students[(idx * 3) % len(strong_students)]
        if topic == "database_indexing":
            course_code = "DA210"
        elif topic == "neural_retrieval":
            course_code = "CS301" if idx % 2 == 0 else "CS405"
        elif topic == "capstone_mentorship":
            course_code = "SE402"
        else:
            course_code = "IS412"
        course = next(c for c in COURSES_DATA if c["code"] == course_code)
        title = f"{title_base} — {stu['full_name']}"

        if topic == "database_indexing":
            abstract = (
                f"This coursework submission by {stu['full_name']} ({stu['student_id']}) investigates relational "
                f"database indexing strategies for {course_code}. Using B-tree composite indexes on student_id and "
                f"course_code, full-table scan latency dropped from 42.3 ms to 0.8 ms across 50,000 synthetic rows."
            )
            methods = (
                "We normalized enrollment tables to Third Normal Form, benchmarked EXPLAIN QUERY PLAN outputs, and "
                "analyzed trade-offs between write amplification and read throughput under concurrent academic queries."
            )
            results = (
                "Experimental results confirm that covering indexes eliminate redundant disk I/O while preserving ACID "
                "consistency during end-of-term grade updates."
            )
        elif topic == "neural_retrieval":
            abstract = (
                f"Submitted for {course_code}, this study by {stu['full_name']} ({stu['student_id']}) evaluates dense "
                f"semantic retrieval using all-MiniLM-L6-v2 embeddings indexed in FAISS against lexical Okapi BM25."
            )
            methods = (
                "Documents were tokenized, stemmed with PorterStemmer for lexical baselines, and encoded into 384-dimensional "
                "L2-normalized vectors for inner-product similarity search. Reciprocal Rank Fusion (k=60) merged both rankings."
            )
            results = (
                "While BM25 excelled on exact course codes and student identifiers, hybrid RRF improved Mean Average Precision "
                "and NDCG@5 on paraphrased conceptual queries exhibiting vocabulary mismatch."
            )
        elif topic == "capstone_mentorship":
            abstract = (
                f"This capstone document by {stu['full_name']} ({stu['student_id']}) outlines the design, supervision "
                f"milestones, and evaluation protocol for a unified academic retrieval platform under {course['instructor']}."
            )
            methods = (
                "The architecture integrates FastAPI microservices, SQLite relational storage, XML XPath parsing, and "
                "Linear SVM document categorization validated via 5-fold stratified cross-validation."
            )
            results = (
                "Preliminary benchmarks demonstrate sub-25 ms response times and strong stakeholder satisfaction during "
                "advising workflow walkthroughs."
            )
        else:
            abstract = (
                f"This essay by {stu['full_name']} ({stu['student_id']}) analyzes citation integrity, plagiarism prevention, "
                f"and transparent attribution in university computing coursework."
            )
            methods = "We review institutional honor codes, similarity detection thresholds, and formative citation training."
            results = "Clear rubric expectations paired with early draft feedback significantly reduce unintentional source misuse."

        fname = f"{doc_id}_{stu['student_id']}_{course_code}.docx"
        fpath = UNSTRUCTURED_DIR / "docx_assignments" / fname
        _write_docx(
            fpath,
            title,
            [
                f"Coursework ID: {doc_id} | Student: {stu['full_name']} ({stu['student_id']})",
                f"Course: {course_code} ({course['title']}) | Department: {course['department']} | Term: {course['term']}",
            ],
            [
                ("Abstract", abstract),
                ("Methodology", methods),
                ("Experimental Results", results),
            ],
        )
        manifest.append({
            "doc_id": doc_id, "doc_type": "Assignment", "file_path": str(fpath.relative_to(BASE_DIR)).replace("\\", "/"),
            "title": title, "student_id": stu["student_id"], "course_code": course_code,
            "department": course["department"], "term": course["term"], "author": stu["full_name"],
            "topic_tags": [topic],
        })

    # 3. 20 Advising Emails (.eml)
    email_specs = [
        # 5 Deadline Extension requests (varied phrasing)
        ("deadline_extension", True, "Request for Coursework Deadline Extension"),
        ("deadline_extension", False, "Seeking Extra Time on Upcoming Lab Submission"),
        ("deadline_extension", False, "Extenuating Personal Hardship: Assignment Deferral Request"),
        ("deadline_extension", True, "Medical Documentation and Deadline Extension Inquiry"),
        ("deadline_extension", False, "Requesting Additional Days to Complete Project Report"),
        # 5 Chronic Absenteeism / Missed Lectures emails
        ("chronic_absenteeism", True, "Attendance Warning: Missed Lectures and Labs"),
        ("chronic_absenteeism", False, "Follow-Up Regarding Repeated Absence from Morning Seminars"),
        ("chronic_absenteeism", False, "Personal Hardship Causing Missed Classes This Month"),
        ("chronic_absenteeism", True, "Urgent: Low Attendance Rate in Core Course"),
        ("chronic_absenteeism", False, "Check-In After Missing Three Consecutive Lab Sessions"),
        # 5 Academic Probation Advising emails
        ("probation_advising", True, "Academic Probation Advising Appointment Required"),
        ("probation_advising", False, "GPA Recovery Strategy and Spring Course Load Adjustment"),
        ("probation_advising", True, "Mandatory Advising Check-In: Academic Standing Update"),
        ("probation_advising", False, "Support Plan Following Below-Threshold Semester Grades"),
        ("probation_advising", False, "Tutoring Referral and Study Schedule Review"),
        # 5 Capstone Mentorship / Research Supervision emails
        ("capstone_mentorship", True, "Capstone Research Supervision and Weekly Meeting Slot"),
        ("capstone_mentorship", False, "Senior Thesis Topic Approval and Literature Scope"),
        ("capstone_mentorship", True, "Feedback Request on Capstone Architecture Draft"),
        ("capstone_mentorship", False, "Research Ethics Form and Dataset Access Inquiry"),
        ("academic_integrity", False, "Clarification on Proper Attribution for External Code Snippets"),
    ]

    for idx, (topic, use_explicit_kw, subj_base) in enumerate(email_specs, start=1):
        doc_id = f"EML-{idx:03d}"
        if topic in ("probation_advising", "chronic_absenteeism"):
            stu = probation_students[(idx + 2) % len(probation_students)]
        elif topic == "deadline_extension":
            stu = warning_students[(idx - 1) % len(warning_students)]
        else:
            stu = strong_students[(idx * 2) % len(strong_students)]

        course_code = student_courses[stu["student_id"]][1 % len(student_courses[stu["student_id"]])]
        course = next(c for c in COURSES_DATA if c["code"] == course_code)
        subject = f"[{course_code}] {subj_base} - {stu['student_id']}"

        if topic == "deadline_extension":
            if use_explicit_kw:
                body = (
                    f"Dear {course['instructor']},\n\n"
                    f"I am writing to formally request a 72-hour deadline extension for the upcoming {course_code} "
                    f"coursework submission. I experienced an unexpected family medical emergency this week and have "
                    f"attached supporting documentation for Academic Affairs.\n\n"
                    f"Sincerely,\n{stu['full_name']} ({stu['student_id']})"
                )
            else:
                body = (
                    f"Dear {course['instructor']},\n\n"
                    f"Due to unforeseen personal hardship and a sudden hospitalization in my family, I am struggling to "
                    f"finalize my {course_code} project on time. Could I kindly be granted extra time until Friday evening "
                    f"to submit a complete, well-tested report?\n\n"
                    f"Best regards,\n{stu['full_name']} ({stu['student_id']})"
                )
            sender, recipient = stu["email"], f"{course['instructor'].lower().replace(' ', '.').replace('..', '.')}@smartedu.edu"
        elif topic == "chronic_absenteeism":
            if use_explicit_kw:
                body = (
                    f"Dear {stu['full_name']} ({stu['student_id']}),\n\n"
                    f"Our SIS records indicate your attendance rate in {course_code} has dropped below 70%. "
                    f"Please schedule an advising meeting immediately to discuss your missed lectures and recovery options.\n\n"
                    f"Regards,\n{stu['advisor_name']}"
                )
            else:
                body = (
                    f"Dear {stu['full_name']} ({stu['student_id']}),\n\n"
                    f"I noticed you have been repeatedly missing classes and morning seminars in {course_code} over the "
                    f"past three weeks due to ongoing personal hardship. Let us meet on Thursday to arrange lecture recordings "
                    f"and keep your semester on track.\n\n"
                    f"Warm regards,\n{stu['advisor_name']}"
                )
            sender, recipient = f"{stu['advisor_name'].lower().replace(' ', '.')}@smartedu.edu", stu["email"]
        elif topic == "probation_advising":
            body = (
                f"Dear {stu['full_name']} ({stu['student_id']}),\n\n"
                f"Following end-of-term grade processing, your cumulative GPA of {stu['gpa']:.2f} places you on "
                f"{stu['standing']} in {stu['department']}. Per Academic Affairs policy, please attend a mandatory "
                f"advising session to review your {course_code} workload and tutoring support.\n\n"
                f"Sincerely,\n{stu['advisor_name']}"
            )
            sender, recipient = f"{stu['advisor_name'].lower().replace(' ', '.')}@smartedu.edu", stu["email"]
        elif topic == "capstone_mentorship":
            body = (
                f"Dear {course['instructor']},\n\n"
                f"I have completed the initial benchmark scripts for my {course_code} capstone project and would appreciate "
                f"your supervision feedback during Tuesday office hours. My repository includes unit tests and schema docs.\n\n"
                f"Best regards,\n{stu['full_name']} ({stu['student_id']})"
            )
            sender, recipient = stu["email"], f"{course['instructor'].lower().replace(' ', '.')}@smartedu.edu"
        else:
            body = (
                f"Dear {course['instructor']},\n\n"
                f"Before submitting my {course_code} assignment, I wanted to confirm the proper way to attribute "
                f"open-source indexing snippets so there is zero ambiguity regarding citation compliance.\n\n"
                f"Best regards,\n{stu['full_name']} ({stu['student_id']})"
            )
            sender, recipient = stu["email"], f"{course['instructor'].lower().replace(' ', '.')}@smartedu.edu"

        fname = f"{doc_id}_{stu['student_id']}_{course_code}.eml"
        fpath = UNSTRUCTURED_DIR / "emails" / fname
        _write_eml(fpath, sender, recipient, subject, f"Mon, {(idx % 27) + 1:02d} Nov 2025 10:15:00 -0500", body)
        manifest.append({
            "doc_id": doc_id, "doc_type": "Advising Email", "file_path": str(fpath.relative_to(BASE_DIR)).replace("\\", "/"),
            "title": subject, "student_id": stu["student_id"], "course_code": course_code,
            "department": stu["department"], "term": course["term"], "author": sender,
            "topic_tags": [topic],
        })

    # 4. 20 Course Feedback Notes (.txt)
    txt_specs = [
        ("lab_infrastructure", True, "Course Feedback: Outdated Lab Computers and Slow Grading"),
        ("lab_infrastructure", False, "Student Evaluation: Aging Workstations and Delayed TA Feedback"),
        ("lab_infrastructure", False, "End-of-Term Survey: Hardware Bottlenecks in Practical Sessions"),
        ("lab_infrastructure", True, "Lab Resource Critique: Slow Grading Turnaround and Software Crashes"),
        ("lab_infrastructure", False, "Cohort Feedback: Need Modern GPUs and Faster Assignment Marking"),
        ("database_indexing", True, "Course Evaluation: Excellent SQL Indexing and Query Tuning Labs"),
        ("database_indexing", False, "Student Feedback: Practical B-Tree Optimization Exercises Were Valuable"),
        ("database_indexing", True, "Teaching Feedback: Clear Normalization Walkthroughs in DA210"),
        ("neural_retrieval", True, "Course Survey: Hands-On Semantic Search and FAISS Labs"),
        ("neural_retrieval", False, "Student Review: Transformer Embeddings Demystified Vocabulary Mismatch"),
        ("neural_retrieval", True, "Evaluation Note: Strong Balance Between BM25 Theory and Neural Search"),
        ("probation_advising", False, "Advisor Meeting Note: Student Motivated to Improve GPA Through Tutoring"),
        ("probation_advising", True, "Academic Support Note: Weekly Study Plan Reducing Probation Risk"),
        ("deadline_extension", False, "Course Survey: Appreciation for Compassionate Extension Policy"),
        ("chronic_absenteeism", False, "Peer Observation: Morning Seminar Attendance Drops During Midterms"),
        ("capstone_mentorship", True, "Capstone Feedback: Constructive Weekly Mentorship and Code Reviews"),
        ("capstone_mentorship", False, "Thesis Survey: Clear Rubric and Supportive Faculty Supervision"),
        ("lab_infrastructure", False, "Anonymous Survey: Classroom Projectors and Lab PCs Require Upgrade"),
        ("database_indexing", False, "Student Comment: SQL Execution Plan Debugging Helped Internship Prep"),
        ("neural_retrieval", False, "Course Evaluation: Loved Comparing Boolean, TF-IDF, and Hybrid RRF"),
    ]

    for idx, (topic, use_explicit_kw, title_base) in enumerate(txt_specs, start=1):
        doc_id = f"TXT-{idx:03d}"
        stu = students[(idx * 5) % len(students)]
        if topic == "lab_infrastructure":
            course_code = ["CS204", "DA210", "SE208", "CS301"][idx % 4]
        elif topic == "database_indexing":
            course_code = "DA210"
        elif topic == "neural_retrieval":
            course_code = "CS301"
        elif topic == "capstone_mentorship":
            course_code = "SE402"
        else:
            course_code = student_courses[stu["student_id"]][0]
        course = next(c for c in COURSES_DATA if c["code"] == course_code)
        title = f"{title_base} ({course_code})"

        if topic == "lab_infrastructure":
            if use_explicit_kw:
                text_body = (
                    f"Course Evaluation ID: {doc_id}\nCourse: {course_code} - {course['title']}\n"
                    f"Department: {course['department']} | Term: {course['term']}\n"
                    f"Student Rating: 3.1 / 5.0\n\n"
                    f"Strengths: The lecture slides and coding demonstrations were well structured.\n"
                    f"Areas for Improvement: Outdated lab computers froze frequently during indexing exercises, "
                    f"and slow grading turnaround left students waiting four weeks for midterm feedback."
                )
            else:
                text_body = (
                    f"Course Evaluation ID: {doc_id}\nCourse: {course_code} - {course['title']}\n"
                    f"Department: {course['department']} | Term: {course['term']}\n"
                    f"Student Rating: 3.2 / 5.0\n\n"
                    f"Strengths: Instructor explained theoretical concepts clearly.\n"
                    f"Areas for Improvement: Aging desktop machines in Lab B lacked sufficient memory, and "
                    f"delayed marking of coursework meant we received comments only after the final exam."
                )
        elif topic == "database_indexing":
            text_body = (
                f"Course Evaluation ID: {doc_id}\nCourse: {course_code} - {course['title']}\n"
                f"Department: {course['department']} | Term: {course['term']}\n"
                f"Student Rating: 4.8 / 5.0\n\n"
                f"Strengths: The SQL B-tree indexing and query plan optimization labs directly improved our "
                f"understanding of relational database performance.\n"
                f"Areas for Improvement: Include one additional workshop on distributed partitioning."
            )
        elif topic == "neural_retrieval":
            text_body = (
                f"Course Evaluation ID: {doc_id}\nCourse: {course_code} - {course['title']}\n"
                f"Department: {course['department']} | Term: {course['term']}\n"
                f"Student Rating: 4.9 / 5.0\n\n"
                f"Strengths: Comparing Okapi BM25 against dense MiniLM embeddings in FAISS gave practical insight "
                f"into resolving vocabulary mismatch via Reciprocal Rank Fusion.\n"
                f"Areas for Improvement: None; pacing was ideal."
            )
        else:
            text_body = (
                f"Advisor & Course Note ID: {doc_id}\nLinked Student: {stu['full_name']} ({stu['student_id']})\n"
                f"Course: {course_code} - {course['title']} | Department: {course['department']}\n"
                f"Student Rating: 4.4 / 5.0\n\n"
                f"Strengths: Supportive faculty mentoring, transparent assessment criteria, and constructive weekly feedback.\n"
                f"Areas for Improvement: Earlier publication of office-hour booking slots."
            )

        fname = f"{doc_id}_{stu['student_id']}_{course_code}.txt"
        fpath = UNSTRUCTURED_DIR / "feedback_notes" / fname
        fpath.write_text(text_body, encoding="utf-8")
        manifest.append({
            "doc_id": doc_id, "doc_type": "Course Feedback", "file_path": str(fpath.relative_to(BASE_DIR)).replace("\\", "/"),
            "title": title, "student_id": stu["student_id"], "course_code": course_code,
            "department": course["department"], "term": course["term"], "author": "Institutional Survey",
            "topic_tags": [topic],
        })

    manifest_path = UNSTRUCTURED_DIR / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    return manifest


def generate_eval_queries(manifest: list[dict[str, Any]]) -> None:
    """Generate 30 deterministic benchmark queries (10 Structured, 12 Unstructured, 8 Cross-Modal Hybrid)."""
    db_path = STRUCTURED_DIR / "smartedu.db"
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    xml_tree = ET.parse(STRUCTURED_DIR / "courses_catalog.xml")
    xml_root = xml_tree.getroot()

    structured_queries = []

    # S1-S7: SQL queries
    s1 = [r["student_id"] for r in cur.execute("SELECT student_id FROM students WHERE department='Computer Science' AND standing='Academic Probation'")]
    structured_queries.append({
        "query_id": "S1", "subtype": "SQL", "description": "Computer Science students on Academic Probation",
        "params": {"department": "Computer Science", "standing": "Academic Probation"}, "expected_ids": sorted(s1),
    })

    s2 = [r["student_id"] for r in cur.execute("SELECT student_id FROM students WHERE gpa >= 3.60 AND department='Data Analytics'")]
    structured_queries.append({
        "query_id": "S2", "subtype": "SQL", "description": "Data Analytics Dean's List students (GPA >= 3.60)",
        "params": {"department": "Data Analytics", "min_gpa": 3.60}, "expected_ids": sorted(s2),
    })

    s3 = [r["student_id"] for r in cur.execute(
        """SELECT s.student_id FROM students s
           JOIN (SELECT student_id, AVG(attendance_rate) AS avg_att FROM attendance GROUP BY student_id) a
           ON s.student_id = a.student_id
           WHERE s.gpa <= 2.20 AND a.avg_att <= 0.75"""
    )]
    structured_queries.append({
        "query_id": "S3", "subtype": "SQL", "description": "At-risk students with GPA <= 2.20 and avg attendance <= 75%",
        "params": {"max_gpa": 2.20, "max_attendance": 0.75}, "expected_ids": sorted(s3),
    })

    s4 = [r["student_id"] for r in cur.execute(
        "SELECT DISTINCT student_id FROM enrollments WHERE course_code='CS301'"
    )]
    structured_queries.append({
        "query_id": "S4", "subtype": "SQL", "description": "Students enrolled in CS301",
        "params": {"course_code": "CS301"}, "expected_ids": sorted(s4),
    })

    s5 = [r["student_id"] for r in cur.execute(
        "SELECT student_id FROM students WHERE year_level=4 AND department='Software Engineering'"
    )]
    structured_queries.append({
        "query_id": "S5", "subtype": "SQL", "description": "Year 4 Software Engineering students",
        "params": {"department": "Software Engineering", "year_level": 4}, "expected_ids": sorted(s5),
    })

    s6 = [r["student_id"] for r in cur.execute(
        "SELECT student_id FROM students WHERE standing='Academic Warning' AND enrollment_term='Fall 2025'"
    )]
    structured_queries.append({
        "query_id": "S6", "subtype": "SQL", "description": "Fall 2025 students on Academic Warning",
        "params": {"standing": "Academic Warning", "term": "Fall 2025"}, "expected_ids": sorted(s6),
    })

    s7 = [r["student_id"] for r in cur.execute(
        "SELECT DISTINCT student_id FROM enrollments WHERE course_code='DA210' AND overall_score >= 80.0"
    )]
    structured_queries.append({
        "query_id": "S7", "subtype": "SQL", "description": "Students scoring >= 80 in DA210",
        "params": {"course_code": "DA210", "min_score": 80.0}, "expected_ids": sorted(s7),
    })

    # S8-S10: XML XPath queries
    s8 = [el.get("code") for el in xml_root.findall(".//course[@department='Computer Science']")]
    structured_queries.append({
        "query_id": "S8", "subtype": "XML", "description": "XML XPath: All Computer Science courses",
        "xpath": ".//course[@department='Computer Science']", "expected_ids": sorted(s8),
    })

    s9 = [el.get("code") for el in xml_root.findall(".//course") if any(p.text == "CS204" for p in el.findall("./prerequisites/prereq"))]
    structured_queries.append({
        "query_id": "S9", "subtype": "XML", "description": "XML XPath: Courses requiring CS204 as prerequisite",
        "xpath": ".//course[prerequisites/prereq='CS204']", "expected_ids": sorted(s9),
    })

    s10 = [el.get("code") for el in xml_root.findall(".//course") if el.findtext("credits") == "30"]
    structured_queries.append({
        "query_id": "S10", "subtype": "XML", "description": "XML XPath: 30-credit capstone courses",
        "xpath": ".//course[credits='30']", "expected_ids": sorted(s10),
    })

    # Load student standing from SQLite before closing so cross-modal filters (e.g. H1) resolve accurately
    student_standing = dict(conn.execute("SELECT student_id, standing FROM students").fetchall())
    conn.close()

    # Helper to build graded relevance dict from manifest topic_tags
    def rel_by_topic(primary_tag: str, secondary_tag: str | None = None, doc_types: set[str] | None = None) -> dict[str, int]:
        rel: dict[str, int] = {}
        for d in manifest:
            if doc_types and d["doc_type"] not in doc_types:
                continue
            tags = set(d["topic_tags"])
            if primary_tag in tags:
                rel[d["doc_id"]] = 2
            elif secondary_tag and secondary_tag in tags:
                rel[d["doc_id"]] = 1
        return rel

    # 12 Unstructured queries (4 Exact/Keyword, 4 Topical, 4 Conceptual/Vocabulary-Mismatch)
    pdf1 = manifest[0]
    docx6 = next(d for d in manifest if d["doc_id"] == "DOCX-006")
    unstructured_queries = [
        # Exact/Keyword (U1-U4)
        {
            "query_id": "U1", "subtype": "Exact/Keyword",
            "query": f"{pdf1['student_id']} {pdf1['course_code']} SEC-402 citation",
            "relevant_docs": {pdf1["doc_id"]: 2, **{d["doc_id"]: 1 for d in manifest if "academic_integrity" in d["topic_tags"] and d["doc_id"] != pdf1["doc_id"]}},
        },
        {
            "query_id": "U2", "subtype": "Exact/Keyword",
            "query": f"{docx6['student_id']} {docx6['course_code']} FAISS all-MiniLM-L6-v2",
            "relevant_docs": {docx6["doc_id"]: 2, **{d["doc_id"]: 1 for d in manifest if "neural_retrieval" in d["topic_tags"] and d["doc_id"] != docx6["doc_id"]}},
        },
        {
            "query_id": "U3", "subtype": "Exact/Keyword",
            "query": "DA210 B-tree composite indexes EXPLAIN QUERY PLAN",
            "relevant_docs": rel_by_topic("database_indexing"),
        },
        {
            "query_id": "U4", "subtype": "Exact/Keyword",
            "query": "CS301 Okapi BM25 Reciprocal Rank Fusion k=60",
            "relevant_docs": rel_by_topic("neural_retrieval"),
        },
        # Multi-term Topical (U5-U8)
        {
            "query_id": "U5", "subtype": "Topical",
            "query": "relational database schema normalization and SQL query latency tuning",
            "relevant_docs": rel_by_topic("database_indexing"),
        },
        {
            "query_id": "U6", "subtype": "Topical",
            "query": "academic probation recovery plan and mandatory tutoring advising",
            "relevant_docs": rel_by_topic("probation_advising", "chronic_absenteeism"),
        },
        {
            "query_id": "U7", "subtype": "Topical",
            "query": "senior capstone research supervision and thesis methodology feedback",
            "relevant_docs": rel_by_topic("capstone_mentorship"),
        },
        {
            "query_id": "U8", "subtype": "Topical",
            "query": "dense semantic embeddings versus lexical ranking in information retrieval",
            "relevant_docs": rel_by_topic("neural_retrieval"),
        },
        # Conceptual / Vocabulary Mismatch (U9-U12)
        {
            "query_id": "U9", "subtype": "Semantic/Paraphrased",
            "query": "disciplinary inquiry for presenting borrowed internet prose without scholarly attribution",
            "relevant_docs": rel_by_topic("academic_integrity"),
        },
        {
            "query_id": "U10", "subtype": "Semantic/Paraphrased",
            "query": "chronic truancy and missing early lectures due to personal hardship",
            "relevant_docs": rel_by_topic("chronic_absenteeism", "probation_advising"),
        },
        {
            "query_id": "U11", "subtype": "Semantic/Paraphrased",
            "query": "requesting extra days for coursework submission after family hospitalization",
            "relevant_docs": rel_by_topic("deadline_extension"),
        },
        {
            "query_id": "U12", "subtype": "Semantic/Paraphrased",
            "query": "slow assessment turnaround and obsolete workstations in practical rooms",
            "relevant_docs": rel_by_topic("lab_infrastructure"),
        },
    ]

    # 8 Cross-Modal Hybrid Queries (H1-H8): structured metadata filters + unstructured thematic search
    hybrid_queries = []
    hybrid_specs = [
        ("H1", "Academic Probation students with intervention reports or advising emails", {"standing": "Academic Probation"}, "probation_advising"),
        ("H2", "Computer Science documents about neural retrieval or embeddings", {"department": "Computer Science"}, "neural_retrieval"),
        ("H3", "Data Analytics coursework on database indexing and SQL optimization", {"department": "Data Analytics"}, "database_indexing"),
        ("H4", "Software Engineering capstone mentorship and thesis supervision", {"department": "Software Engineering"}, "capstone_mentorship"),
        ("H5", "PDF reports concerning citation violations and unattributed copying", {"doc_type": "PDF Report"}, "academic_integrity"),
        ("H6", "Advising emails from students requesting extra time on submissions", {"doc_type": "Advising Email"}, "deadline_extension"),
        ("H7", "Course feedback criticizing aging workstations and slow grading", {"doc_type": "Course Feedback"}, "lab_infrastructure"),
        ("H8", "Spring 2026 probation or absenteeism cases requiring advising", {"term": "Spring 2026"}, "chronic_absenteeism"),
    ]
    for qid, qtext, filters, tag in hybrid_specs:
        rel: dict[str, int] = {}
        for d in manifest:
            match_filter = True
            for fk, fv in filters.items():
                val = student_standing.get(d.get("student_id")) if fk == "standing" else d.get(fk)
                if val != fv:
                    match_filter = False
                    break
            if match_filter and tag in d["topic_tags"]:
                rel[d["doc_id"]] = 2
            elif match_filter and qid == "H8" and "probation_advising" in d["topic_tags"]:
                rel[d["doc_id"]] = 1
        # Ensure non-empty ground truth
        if not rel:
            for d in manifest:
                if tag in d["topic_tags"]:
                    rel[d["doc_id"]] = 2
            filters = {}
        hybrid_queries.append({
            "query_id": qid,
            "query": qtext,
            "filters": filters,
            "relevant_docs": rel,
        })

    eval_payload = {
        "structured_queries": structured_queries,
        "unstructured_queries": unstructured_queries,
        "hybrid_queries": hybrid_queries,
    }
    (EVAL_DIR / "eval_queries.json").write_text(json.dumps(eval_payload, indent=2), encoding="utf-8")


def main() -> None:
    rng = random.Random(SEED)
    STRUCTURED_DIR.mkdir(parents=True, exist_ok=True)
    for sub in ("pdf_reports", "docx_assignments", "emails", "feedback_notes"):
        (UNSTRUCTURED_DIR / sub).mkdir(parents=True, exist_ok=True)
    EVAL_DIR.mkdir(parents=True, exist_ok=True)

    students, student_courses = generate_sqlite_db(rng)
    generate_xml_catalog()
    manifest = generate_unstructured_corpus(rng, students, student_courses)
    generate_eval_queries(manifest)

    print(f"Generated {len(students)} students, {len(COURSES_DATA)} courses, {len(manifest)} unstructured docs.")


if __name__ == "__main__":
    main()
