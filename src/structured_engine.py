"""
Structured retrieval engines for SmartEdU:
1. Parameterized SQLite relational query engine (zero SQL injection risk).
2. XML XPath retrieval engine using lxml.etree for full XPath 1.0 predicates.
"""

from __future__ import annotations

from contextlib import closing
import sqlite3
from pathlib import Path
from typing import Any

from lxml import etree


class StructuredEngine:
    """Executes deterministic SQLite queries and XML XPath course lookups."""

    def __init__(self, db_path: Path | str, xml_path: Path | str) -> None:
        self.db_path = Path(db_path)
        self.xml_path = Path(xml_path)
        self._xml_tree = etree.parse(str(self.xml_path))
        self._xml_root = self._xml_tree.getroot()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def search_students(
        self,
        department: str | None = None,
        standing: str | None = None,
        min_gpa: float | None = None,
        max_gpa: float | None = None,
        max_attendance: float | None = None,
        year_level: int | None = None,
        term: str | None = None,
        course_code: str | None = None,
        min_score: float | None = None,
        keyword: str | None = None,
    ) -> list[dict[str, Any]]:
        """Run a parameterized relational query across students, enrollments, and attendance."""
        clauses: list[str] = []
        params: list[Any] = []

        if department:
            clauses.append("s.department = ?")
            params.append(department)
        if standing:
            clauses.append("s.standing = ?")
            params.append(standing)
        if min_gpa is not None:
            clauses.append("s.gpa >= ?")
            params.append(float(min_gpa))
        if max_gpa is not None:
            clauses.append("s.gpa <= ?")
            params.append(float(max_gpa))
        if year_level is not None:
            clauses.append("s.year_level = ?")
            params.append(int(year_level))
        if term:
            clauses.append("s.enrollment_term = ?")
            params.append(term)
        if keyword:
            like = f"%{keyword.strip()}%"
            clauses.append("(s.student_id LIKE ? OR s.full_name LIKE ? OR s.advisor_name LIKE ?)")
            params.extend([like, like, like])

        join_enroll = ""
        if course_code:
            join_enroll = "JOIN enrollments e ON s.student_id = e.student_id"
            clauses.append("e.course_code = ?")
            params.append(course_code)
            if min_score is not None:
                clauses.append("e.overall_score >= ?")
                params.append(float(min_score))

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        having_sql = ""
        if max_attendance is not None:
            having_sql = "HAVING avg_attendance <= ?"
            params.append(float(max_attendance))

        sql = f"""
            SELECT DISTINCT s.student_id, s.full_name, s.email, s.department,
                   s.year_level, s.gpa, s.standing, s.advisor_name, s.enrollment_term,
                   ROUND(COALESCE(AVG(a.attendance_rate), 1.0), 3) AS avg_attendance
            FROM students s
            LEFT JOIN attendance a ON s.student_id = a.student_id
            {join_enroll}
            {where_sql}
            GROUP BY s.student_id
            {having_sql}
            ORDER BY s.student_id ASC
        """
        with closing(self._connect()) as conn:
            rows = conn.execute(sql, params).fetchall()
        return [dict(r) for r in rows]

    def get_student_academic_profile(self, student_id: str) -> dict[str, Any] | None:
        """Retrieve complete relational profile, enrollments, and attendance for one student."""
        with closing(self._connect()) as conn:
            stu = conn.execute(
                """
                SELECT s.*, ROUND(COALESCE(AVG(a.attendance_rate), 1.0), 3) AS avg_attendance
                FROM students s
                LEFT JOIN attendance a ON s.student_id = a.student_id
                WHERE s.student_id = ?
                GROUP BY s.student_id
                """,
                (student_id,),
            ).fetchone()
            if not stu:
                return None

            enrollments = conn.execute(
                """
                SELECT e.course_code, c.title, e.term, e.midterm_score, e.coursework_score,
                       e.final_score, e.overall_score, e.letter_grade, e.status
                FROM enrollments e
                JOIN courses c ON e.course_code = c.course_code
                WHERE e.student_id = ?
                ORDER BY e.course_code
                """,
                (student_id,),
            ).fetchall()

            attendance = conn.execute(
                """
                SELECT course_code, period, sessions_held, sessions_attended,
                       attendance_rate, unexcused_absences
                FROM attendance
                WHERE student_id = ?
                ORDER BY course_code, period
                """,
                (student_id,),
            ).fetchall()

        return {
            "student": dict(stu),
            "enrollments": [dict(r) for r in enrollments],
            "attendance": [dict(r) for r in attendance],
        }

    def get_department_summary(self) -> list[dict[str, Any]]:
        """Aggregate student counts, mean GPA, and probation counts per department."""
        with closing(self._connect()) as conn:
            rows = conn.execute(
                """
                SELECT department,
                       COUNT(*) AS student_count,
                       ROUND(AVG(gpa), 2) AS mean_gpa,
                       SUM(CASE WHEN standing = 'Academic Probation' THEN 1 ELSE 0 END) AS probation_count,
                       SUM(CASE WHEN standing = "Dean's List" THEN 1 ELSE 0 END) AS deans_list_count
                FROM students
                GROUP BY department
                ORDER BY department
                """
            ).fetchall()
        return [dict(r) for r in rows]

    def query_xml_courses(
        self,
        department: str | None = None,
        credits: int | None = None,
        prereq_code: str | None = None,
        outcome_keyword: str | None = None,
        xpath_expr: str | None = None,
    ) -> list[dict[str, Any]]:
        """Query the XML course catalog via explicit XPath or structured filters."""
        kw_lower = outcome_keyword.lower().strip() if outcome_keyword else ""
        if xpath_expr:
            nodes = self._xml_root.xpath(xpath_expr)
        else:
            predicates: list[str] = []
            if department:
                predicates.append(f"@department={self._xpath_literal(department)}")
            if credits is not None:
                predicates.append(f"credits={self._xpath_literal(str(credits))}")
            if prereq_code:
                predicates.append(f"prerequisites/prereq={self._xpath_literal(prereq_code)}")
            if kw_lower:
                kw_lit = self._xpath_literal(kw_lower)
                upper = "'ABCDEFGHIJKLMNOPQRSTUVWXYZ'"
                lower = "'abcdefghijklmnopqrstuvwxyz'"
                predicates.append(
                    "("
                    f"contains(translate(title, {upper}, {lower}), {kw_lit}) or "
                    f"contains(translate(syllabus_summary, {upper}, {lower}), {kw_lit}) or "
                    f"learning_outcomes/outcome[contains(translate(., {upper}, {lower}), {kw_lit})]"
                    ")"
                )
            expr = f".//course[{' and '.join(predicates)}]" if predicates else ".//course"
            nodes = self._xml_root.xpath(expr)

        results: list[dict[str, Any]] = []
        for node in nodes:
            if not isinstance(node, etree._Element) or node.tag != "course":
                continue
            outcomes = [o.text or "" for o in node.findall("./learning_outcomes/outcome")]
            summary = node.findtext("syllabus_summary") or ""
            title = node.findtext("title") or ""
            if xpath_expr and kw_lower and kw_lower not in (" ".join(outcomes) + " " + summary + " " + title).lower():
                continue
            results.append({
                "course_code": node.get("code", ""),
                "department": node.get("department", ""),
                "title": title,
                "instructor": node.findtext("instructor") or "",
                "credits": int(node.findtext("credits") or 0),
                "term": node.findtext("term") or "",
                "prerequisites": [p.text for p in node.findall("./prerequisites/prereq") if p.text],
                "learning_outcomes": outcomes,
                "assessments": [
                    {"component": a.text or "", "weight": a.get("weight", "")}
                    for a in node.findall("./assessments/component")
                ],
                "syllabus_summary": summary,
            })
        return sorted(results, key=lambda x: x["course_code"])

    @staticmethod
    def _xpath_literal(value: str) -> str:
        """Safely quote a string literal for XPath 1.0."""
        if "'" not in value:
            return f"'{value}'"
        if '"' not in value:
            return f'"{value}"'
        parts = value.split("'")
        return "concat(" + ", \"'\", ".join(f"'{p}'" for p in parts) + ")"
