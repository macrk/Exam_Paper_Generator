"""
marks_engine.py - Generate internal marks Excel sheets from template and
                  query subjects from subjects.db (new_syllabus).
"""
import os
import sqlite3
import logging
from typing import List, Dict, Optional

import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

from config import TEMPLATE_DIR, OUTPUT_DIR, DATA_DIR

logger = logging.getLogger(__name__)

SUBJECTS_DB    = os.path.join(DATA_DIR, "subjects.db")
TEMPLATE_FILE  = os.path.join(TEMPLATE_DIR, "internal_marks_template.xlsx")
DATA_START_ROW = 11   # first student row in the template
TEMPLATE_DATA_ROWS = 7  # blank rows (11-17) in the original template
SIG_ROWS_COUNT = 6    # signature section rows (18-23 in the original)

_ORDINALS = {1:"1st",2:"2nd",3:"3rd",4:"4th",5:"5th",6:"6th",7:"7th",8:"8th"}

# Map student.semester text → integer (handles "2nd Sem", "2nd", "2", etc.)
_SEM_TEXT_TO_NUM = {
    **{f"{o} Sem": n for n, o in _ORDINALS.items()},
    **{f"{o} Semester": n for n, o in _ORDINALS.items()},
    **{str(n): n for n in range(1, 9)},
}


def sem_text_to_num(sem_text: str) -> Optional[int]:
    """Convert '2nd Sem' → 2, '3rd Semester' → 3, '4' → 4, etc."""
    return _SEM_TEXT_TO_NUM.get(sem_text.strip())


def sem_num_to_text(sem_num: int) -> str:
    """Convert 2 → '2nd Sem'."""
    return f"{_ORDINALS.get(sem_num, str(sem_num))} Sem"


def sem_label_long(sem_num: int) -> str:
    return f"{_ORDINALS.get(sem_num, str(sem_num))} Semester"


# ──────────────────────────── Subject queries ──────────────────────────────

def get_semesters() -> List[int]:
    """All distinct semester numbers in new_syllabus."""
    conn = sqlite3.connect(SUBJECTS_DB)
    cur = conn.cursor()
    rows = cur.execute(
        "SELECT DISTINCT semester FROM new_syllabus ORDER BY semester"
    ).fetchall()
    conn.close()
    return [r[0] for r in rows]


def get_subjects(semester_num: int) -> List[Dict]:
    """Subjects for a semester from new_syllabus."""
    conn = sqlite3.connect(SUBJECTS_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    rows = cur.execute(
        "SELECT course_code, subject_name, subject_type "
        "FROM new_syllabus WHERE semester=? ORDER BY id",
        (semester_num,),
    ).fetchall()
    conn.close()
    return [dict(r) for r in rows]


def get_subject(course_code: str) -> Optional[Dict]:
    """Single subject by course_code."""
    conn = sqlite3.connect(SUBJECTS_DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    row = cur.execute(
        "SELECT course_code, subject_name, subject_type, semester "
        "FROM new_syllabus WHERE course_code=?",
        (course_code,),
    ).fetchone()
    conn.close()
    return dict(row) if row else None


# ──────────────────────────── Excel helpers ────────────────────────────────

def _copy_cell_style(src, dst) -> None:
    """Copy formatting from one openpyxl cell to another."""
    if src.has_style:
        dst.font        = src.font.copy()
        dst.border      = src.border.copy()
        dst.fill        = src.fill.copy()
        dst.number_format = src.number_format
        dst.alignment   = src.alignment.copy()


def _copy_row_style(ws, src_row: int, dst_row: int) -> None:
    for col in range(1, ws.max_column + 1):
        _copy_cell_style(ws.cell(src_row, col), ws.cell(dst_row, col))


# ──────────────────────────── Generation ──────────────────────────────────

def generate_marks_sheet(
    course_code: str,
    subject_name: str,
    semester_num: int,
    batch: str,
    students: List[Dict],
    output_name: Optional[str] = None,
) -> str:
    """
    Fill the internal_marks_template.xlsx with marks data and save to output/.

    students: list of dicts with keys:
        name, assignment (0-5), attendance (0-5), examination (0-10), total (0-20)

    Returns absolute path of the saved file.
    """
    if not os.path.exists(TEMPLATE_FILE):
        raise FileNotFoundError(f"Template not found: {TEMPLATE_FILE}")

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not output_name:
        safe_code = course_code.replace(" ", "_")
        safe_name = "".join(
            c for c in subject_name if c.isalnum() or c in " _-"
        ).strip().replace(" ", "_")
        batch_part = f"_{batch}" if batch else ""
        output_name = f"{safe_code}_{safe_name}{batch_part}.xlsx"

    output_path = os.path.join(OUTPUT_DIR, output_name)

    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb.active

    # ── Fill header fields ──
    ws["A4"] = (
        f"Year/Semester: {sem_label_long(semester_num)}"
        + (f" / {batch}" if batch else "")
    )
    ws["A8"] = f"Subject Code: {course_code}"
    ws["C8"] = f"Subject Name: {subject_name}"

    # ── Expand rows if we have more students than template slots ──
    n = len(students)
    if n > TEMPLATE_DATA_ROWS:
        extra = n - TEMPLATE_DATA_ROWS
        # insert_rows pushes the signature section down automatically
        sig_start = DATA_START_ROW + TEMPLATE_DATA_ROWS
        ws.insert_rows(sig_start, extra)
        # copy row format from first data row to new rows
        for i in range(extra):
            _copy_row_style(ws, DATA_START_ROW, sig_start + i)

    # ── Write student data ──
    for i, stu in enumerate(students):
        row = DATA_START_ROW + i
        ws.cell(row, 1).value = i + 1
        ws.cell(row, 2).value = stu.get("name", "")
        ws.cell(row, 3).value = int(stu.get("assignment", 0))
        ws.cell(row, 4).value = int(stu.get("attendance", 0))
        ws.cell(row, 5).value = int(stu.get("examination", 0))
        ws.cell(row, 6).value = int(stu.get("total", 0))

    # ── Clear leftover blank template rows if fewer students than 7 ──
    if n < TEMPLATE_DATA_ROWS:
        for i in range(n, TEMPLATE_DATA_ROWS):
            row = DATA_START_ROW + i
            for col in range(1, 7):
                ws.cell(row, col).value = None

    wb.save(output_path)
    logger.info("Marks sheet saved: %s", output_path)
    return output_path
