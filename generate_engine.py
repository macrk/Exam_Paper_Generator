"""
generate_engine.py — Class-level DOCX document generation.

Uses python-docx directly since the templates have no Jinja2 placeholders.
Each generator fills table rows and header paragraphs programmatically.
"""

import copy
import logging
import os
import re
from typing import Dict, List, Optional

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import database as db
import marks_engine as me
from config import TEMPLATE_DIR, OUTPUT_DOCUMENTS_DIR as OUTPUT_DIR

logger = logging.getLogger(__name__)

# ──────────────────────────── Template registry ────────────────────────────

TEMPLATE_INFO: Dict[str, Dict] = {
    "Assignment_template.docx": {
        "display": "Assignment Sheet",
        "type": "class_basic",
        "needs_subject": True,
        "needs_marks": False,
        "extra_fields": [],
    },
    "Coverpage_template.docx": {
        "display": "Cover Page",
        "type": "coverpage",
        "needs_subject": False,
        "needs_marks": False,
        "extra_fields": ["title", "year"],
    },
    "Facuilty Attendance for all_template.docx": {
        "display": "Faculty Attendance Log",
        "type": "single_subject",
        "needs_subject": True,
        "needs_marks": False,
        "extra_fields": [],
    },
    "Internal_exam.docx": {
        "display": "Internal Exam Sheet",
        "type": "class_marks",
        "needs_subject": True,
        "needs_marks": True,
        "extra_fields": ["exam_type", "exam_date", "full_marks", "academic_year"],
    },
    "Marks Ledger_template.docx": {
        "display": "Marks Ledger",
        "type": "class_marks",
        "needs_subject": True,
        "needs_marks": True,
        "extra_fields": ["marks_mapping"],
    },
    "Students Attendance Template.docx": {
        "display": "Attendance Register",
        "type": "class_basic",
        "needs_subject": True,
        "needs_marks": False,
        "extra_fields": ["faculty_name"],
    },
    "Teacher's Log Book_template.docx": {
        "display": "Teacher's Log Book",
        "type": "single_subject",
        "needs_subject": True,
        "needs_marks": False,
        "extra_fields": [],
    },
}

ORDERED_TEMPLATES = [
    "Assignment_template.docx",
    "Coverpage_template.docx",
    "Facuilty Attendance for all_template.docx",
    "Internal_exam.docx",
    "Marks Ledger_template.docx",
    "Students Attendance Template.docx",
    "Teacher's Log Book_template.docx",
]


def get_template_info(name: str) -> Dict:
    return TEMPLATE_INFO.get(name, {})


def _sem_text(semester: str) -> str:
    """Format canonical semester string '1'–'8' as a human-readable label for documents."""
    try:
        return me.year_sem_label(int(semester))
    except (ValueError, TypeError):
        return semester


def list_available_templates() -> List[str]:
    return [n for n in ORDERED_TEMPLATES if _template_exists(n)]


def _template_exists(name: str) -> bool:
    return os.path.isfile(os.path.join(TEMPLATE_DIR, name))


# ──────────────────────────── Low-level helpers ────────────────────────────

def _open_template(name: str) -> Document:
    return Document(os.path.join(TEMPLATE_DIR, name))


def _save_doc(doc: Document, filename: str) -> str:
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, filename)
    doc.save(path)
    return path


def _safe_name(*parts: str) -> str:
    """Build a safe .docx filename from parts."""
    joined = "_".join(str(p).strip() for p in parts if p)
    cleaned = re.sub(r'[\\/:*?"<>|]+', "-", joined).replace(" ", "_")
    return cleaned + ".docx"


def _set_para_text(para, text: str) -> None:
    """Replace all runs in a paragraph with one run, preserving first run's font."""
    runs = para.runs
    if not runs:
        para.add_run(text)
        return

    first_r = runs[0]._r
    rPr_el = first_r.find(qn("w:rPr"))
    saved_rPr = copy.deepcopy(rPr_el) if rPr_el is not None else None

    for run in runs:
        para._p.remove(run._r)

    new_r = OxmlElement("w:r")
    if saved_rPr is not None:
        new_r.append(saved_rPr)
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    new_r.append(t)
    para._p.append(new_r)


def _fill_subject_semester(doc: Document, subject: str, semester: str) -> None:
    """Find the 'Subject: ... Semester:' paragraph and fill both values."""
    for para in doc.paragraphs:
        if "Subject:" in para.text and "Semester" in para.text:
            _set_para_text(
                para, f"Subject: {subject:<60}Semester: {semester}"
            )
            return


def _set_cell_text(cell, text: str) -> None:
    """Set first paragraph of a cell to text, preserving font of first run."""
    _set_para_text(cell.paragraphs[0], str(text) if text is not None else "")


def _unique_cells(row) -> List:
    """Return deduplicated cells from a row (merged cells appear once)."""
    seen: set = set()
    result = []
    for cell in row.cells:
        key = id(cell._tc)
        if key not in seen:
            seen.add(key)
            result.append(cell)
    return result


def _insert_rows_before(table, template_row_idx: int,
                        count: int, before_tr) -> None:
    """Clone template row `count` times, inserting each before `before_tr`."""
    src_tr = table.rows[template_row_idx]._tr
    for _ in range(count):
        new_tr = copy.deepcopy(src_tr)
        for t_el in new_tr.findall(".//" + qn("w:t")):
            t_el.text = ""
        before_tr.addprevious(new_tr)


def _ensure_data_rows(table, header_count: int, needed: int,
                      template_row_idx: int, footer_tr=None) -> None:
    """Ensure `needed` data rows exist after `header_count` header rows."""
    available = len(table.rows) - header_count
    if footer_tr is not None:
        available -= 1  # footer doesn't count as data
    extra = needed - available
    if extra > 0:
        ref = footer_tr if footer_tr is not None else table._tbl
        if footer_tr is not None:
            _insert_rows_before(table, template_row_idx, extra, footer_tr)
        else:
            src_tr = table.rows[template_row_idx]._tr
            for _ in range(extra):
                new_tr = copy.deepcopy(src_tr)
                for t_el in new_tr.findall(".//" + qn("w:t")):
                    t_el.text = ""
                table._tbl.append(new_tr)


# ──────────────────────────── 1. Assignment Sheet ─────────────────────────

def generate_assignment(semester: str, batch: str,
                        subject_name: str) -> str:
    """Pre-fill Assignment_template.docx with student names."""
    students = db.filter_students(batch=batch) if batch else db.filter_students(semester=semester)
    doc = _open_template("Assignment_template.docx")
    _fill_subject_semester(doc, subject_name, _sem_text(semester))

    table = doc.tables[0]
    # Template has 1 header row + 16 blank rows
    HEADER = 1
    needed = len(students)
    _ensure_data_rows(table, HEADER, needed, template_row_idx=HEADER)

    for i, stu in enumerate(students):
        cells = _unique_cells(table.rows[HEADER + i])
        if len(cells) >= 2:
            _set_cell_text(cells[0], str(i + 1))
            _set_cell_text(cells[1], stu["name"])

    return _save_doc(doc, _safe_name("Assignment", subject_name[:25], semester, batch))


# ──────────────────────────── 2. Cover Page ───────────────────────────────

def generate_coverpage(title: str, year: str, semester: str = "") -> str:
    """Fill Coverpage_template.docx title and year."""
    doc = _open_template("Coverpage_template.docx")

    for para in doc.paragraphs:
        pt = para.text.strip()
        # The title paragraph contains "Register" and a year number
        if "Register" in pt and any(c.isdigit() for c in pt):
            _set_para_text(para, f"{title}, {year}")
            break

    if semester:
        for para in doc.paragraphs:
            if para.text.strip().startswith("Semester:"):
                _set_para_text(para, f"Semester: {semester}")
                break

    return _save_doc(doc, _safe_name("Coverpage", title[:25], year))


# ──────────────────────────── 3. Faculty Attendance Log ───────────────────

def generate_faculty_attendance(subject_name: str, semester: str) -> str:
    """Fill Faculty Attendance header (table rows remain blank for teacher)."""
    doc = _open_template("Facuilty Attendance for all_template.docx")
    _fill_subject_semester(doc, subject_name, _sem_text(semester))
    return _save_doc(doc, _safe_name("FacultyAttendance", subject_name[:25], semester))


# ──────────────────────────── 4. Internal Exam Sheet ─────────────────────

def generate_internal_exam(
    semester: str,
    batch: str,
    course_code: str,
    subject_name: str,
    exam_type: str,
    exam_date: str,
    full_marks: str,
    academic_year: str,
    program: str = "BCA",
) -> str:
    """Fill Internal_exam.docx from DB marks + user-supplied exam details."""
    students = db.get_marks_for_subject(course_code, semester=semester, batch=batch)
    doc = _open_template("Internal_exam.docx")

    table = doc.tables[0]

    # Known row indices from template inspection:
    # R06: title row  (PRE-BOARD EXAMINATION MARKS SHEET – 2082)
    # R08: Subject / Exam Type
    # R09: Faculty    / Academic Year
    # R10: College    / Date of Exam
    # R11: Program    / Full Marks
    # R13: column header (S.No, Student Name, …)
    # R14: first blank data row
    # R15: footer (Total Students)

    TITLE_ROW       = 6
    SUBJ_ROW        = 8
    FACULTY_ROW     = 9
    DATE_ROW        = 10
    PROGRAM_ROW     = 11
    COL_HEADER_ROW  = 13
    TEMPLATE_ROW    = 14
    FOOTER_ROW      = 15

    # Update title row
    t_cells = _unique_cells(table.rows[TITLE_ROW])
    if t_cells:
        _set_cell_text(t_cells[0],
                       f"{exam_type.upper()} EXAMINATION MARKS SHEET – {academic_year}")

    # Subject + Exam Type row (cells: Subject: | value | _ | Exam Type: | value | _)
    s_cells = table.rows[SUBJ_ROW].cells
    _set_cell_text(s_cells[1], subject_name)
    _set_cell_text(s_cells[4], exam_type)

    # Faculty + Academic Year row
    fy_cells = table.rows[FACULTY_ROW].cells
    _set_cell_text(fy_cells[4], academic_year)

    # College + Date of Exam row
    d_cells = table.rows[DATE_ROW].cells
    _set_cell_text(d_cells[4], exam_date)

    # Program + Full Marks row
    p_cells = table.rows[PROGRAM_ROW].cells
    _set_cell_text(p_cells[1], program)
    _set_cell_text(p_cells[4], full_marks)

    # Student rows
    if students:
        footer_tr = table.rows[FOOTER_ROW]._tr
        extra = len(students) - 1  # template already has 1 blank row
        if extra > 0:
            _insert_rows_before(table, TEMPLATE_ROW, extra, footer_tr)

        for i, stu in enumerate(students):
            row = table.rows[TEMPLATE_ROW + i]
            cells = row.cells
            _set_cell_text(cells[0], str(i + 1))
            _set_cell_text(cells[1], stu["name"])
            _set_cell_text(cells[2], stu["student_id"])
            _set_cell_text(cells[3], str(stu.get("total", "")))

        # Update footer (now shifted down by len(students)-1)
        footer_row = table.rows[FOOTER_ROW + len(students) - 1]
        u_cells = _unique_cells(footer_row)
        if u_cells:
            _set_cell_text(u_cells[0], f"Total Students: {len(students)}")

    return _save_doc(
        doc,
        _safe_name("InternalExam", subject_name[:20], exam_type, batch),
    )


# ──────────────────────────── 5. Marks Ledger ────────────────────────────

def generate_marks_ledger(
    semester: str,
    batch: str,
    course_code: str,
    subject_name: str,
    midterm_key: str,    # 'assignment'|'attendance'|'examination'|'total'
    midterm_fm: str,
    midterm_pm: str,
    preboard_key: str,   # same options, or '' for blank
    preboard_fm: str,
    preboard_pm: str,
) -> str:
    """Fill Marks Ledger with students + marks mapped to Mid-Term / Pre-Board columns."""
    students = db.get_marks_for_subject(course_code, semester=semester, batch=batch)
    doc = _open_template("Marks Ledger_template.docx")
    _fill_subject_semester(doc, subject_name, _sem_text(semester))

    table = doc.tables[0]
    # Template: R00 group header, R01 column label header, R02+ blank data rows
    HEADER = 2
    needed = len(students)
    _ensure_data_rows(table, HEADER, needed, template_row_idx=HEADER)

    for i, stu in enumerate(students):
        cells = _unique_cells(table.rows[HEADER + i])
        # columns: [S.No, Name, MT-FM, MT-PM, MT-OM, PB-FM, PB-PM, PB-OM, Remarks]
        if len(cells) >= 9:
            _set_cell_text(cells[0], str(i + 1))
            _set_cell_text(cells[1], stu["name"])
            _set_cell_text(cells[2], midterm_fm)
            _set_cell_text(cells[3], midterm_pm)
            _set_cell_text(cells[4], str(stu.get(midterm_key, "")) if midterm_key else "")
            _set_cell_text(cells[5], preboard_fm)
            _set_cell_text(cells[6], preboard_pm)
            _set_cell_text(cells[7], str(stu.get(preboard_key, "")) if preboard_key else "")

    return _save_doc(
        doc,
        _safe_name("MarksLedger", subject_name[:25], semester, batch),
    )


# ──────────────────────────── 6. Attendance Register ─────────────────────

def generate_attendance(
    semester: str,
    batch: str,
    subject_name: str,
    faculty_name: str = "",
    program: str = "BCA",
) -> str:
    """Fill Students Attendance Template with student names.

    Template structure (5 tables):
    - Tables with 'Faculty Name' header: fill faculty / course / program
    - Tables with 'SN'/'Student Name' header: fill student names (4 header rows then data)
    """
    students = db.filter_students(batch=batch) if batch else db.filter_students(semester=semester)
    doc = _open_template("Students Attendance Template.docx")

    # Each attendance section = 1 header table + 1 student table
    # Templates has: Table[0](hdr), Table[1](stu), Table[2](stu), Table[3](hdr), Table[4](stu)
    # Fill all header-type tables and all student-type tables

    student_offset = 0  # for paginating students across multiple attendance tables
    for tbl in doc.tables:
        rows = tbl.rows
        if not rows:
            continue
        first_text = rows[0].cells[0].text.strip() if rows[0].cells else ""

        if first_text == "Faculty Name":
            # Header table — fill info
            for row in rows:
                ucells = _unique_cells(row)
                if not ucells:
                    continue
                label = ucells[0].text.strip()
                if label == "Faculty Name" and len(ucells) >= 2:
                    _set_cell_text(ucells[1], faculty_name)
                elif label == "Program" and len(ucells) >= 2:
                    _set_cell_text(ucells[1], program)
                elif label == "Course Name" and len(ucells) >= 2:
                    _set_cell_text(ucells[1], subject_name)

        elif first_text == "SN":
            # Attendance table — 4 header rows (Month/Date/Day/Count), then data rows
            HEADER = 4
            data_rows_in_table = len(rows) - HEADER
            chunk = students[student_offset: student_offset + data_rows_in_table]
            for i, stu in enumerate(chunk):
                cells = rows[HEADER + i].cells
                if len(cells) >= 2:
                    _set_cell_text(cells[0], str(student_offset + i + 1))
                    _set_cell_text(cells[1], stu["name"])
            student_offset += len(chunk)

    return _save_doc(
        doc,
        _safe_name("Attendance", subject_name[:25], semester, batch),
    )


# ──────────────────────────── 7. Teacher's Log Book ──────────────────────

def generate_teacher_logbook(subject_name: str, semester: str) -> str:
    """Fill Teacher's Log Book header (table rows left blank for teacher)."""
    doc = _open_template("Teacher's Log Book_template.docx")
    _fill_subject_semester(doc, subject_name, _sem_text(semester))
    return _save_doc(doc, _safe_name("TeacherLogBook", subject_name[:25], semester))
