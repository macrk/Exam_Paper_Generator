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
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.drawing.image import Image as XLImage

from config import TEMPLATE_DIR, OUTPUT_DIR, DATA_DIR

logger = logging.getLogger(__name__)

SUBJECTS_DB    = os.path.join(DATA_DIR, "subjects.db")
TEMPLATE_FILE  = os.path.join(TEMPLATE_DIR, "internal_marks_template.xlsx")

_LOGO_DIR            = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo")
_TU_LOGO_PATH        = os.path.join(_LOGO_DIR, "tulogo.png")
_UNIVERSAL_LOGO_PATH = os.path.join(_LOGO_DIR, "Universal Logo.png")

DATA_START_ROW = 11   # first student row in the template
TEMPLATE_DATA_ROWS = 7  # blank rows (11-17) in the original template
SIG_ROWS_COUNT = 6    # signature section rows (18-23 in the original)

SYLLABUS_CUTOFF = 2082        # batch >= this year → new_syllabus
_VALID_TABLES   = {"new_syllabus", "old_syllabus"}

_ORDINALS = {1:"1st",2:"2nd",3:"3rd",4:"4th",5:"5th",6:"6th",7:"7th",8:"8th"}
_WORD_ORDINALS = {1:"First",2:"Second",3:"Third",4:"Fourth",5:"Fifth",6:"Sixth",7:"Seventh",8:"Eighth"}

# Subjects that use a single Internal Assessment (100) column instead of the
# standard Assignment / Attendance / Examination breakdown
_SINGLE_ASSESS_SUBJECTS = {"BCA 106"}

# Default max marks per component
_DEFAULT_MARKS = {"assignment": 5, "attendance": 5, "examination": 10, "total": 20}

# Per-subject overrides — add any subject with non-standard marks ranges here
_CUSTOM_MARKS = {
    "CACS203": {"assignment": 10, "attendance": 10, "examination": 20, "total": 40},
}

# Map student.semester text → integer (handles "2nd Sem", "2nd", "2", etc.)
_SEM_TEXT_TO_NUM = {
    **{f"{o} Sem": n for n, o in _ORDINALS.items()},
    **{f"{o} Semester": n for n, o in _ORDINALS.items()},
    **{str(n): n for n in range(1, 9)},
}


def is_single_assessment(course_code: str) -> bool:
    """Return True if the subject uses a single Internal Assessment (100) column."""
    return course_code in _SINGLE_ASSESS_SUBJECTS


def get_marks_config(course_code: str) -> dict:
    """Return max-marks config for a subject (assignment, attendance, examination, total)."""
    return _CUSTOM_MARKS.get(course_code, _DEFAULT_MARKS)


def syllabus_for_batch(batch: str) -> str:
    """Return 'new_syllabus' for batch >= 2082, else 'old_syllabus'."""
    try:
        return "new_syllabus" if int(batch) >= SYLLABUS_CUTOFF else "old_syllabus"
    except (ValueError, TypeError):
        return "new_syllabus"


def sem_text_to_num(sem_text) -> Optional[int]:
    """Convert '2nd Sem' → 2, '3rd Semester' → 3, '4' → 4, etc."""
    if not sem_text:
        return None
    return _SEM_TEXT_TO_NUM.get(str(sem_text).strip())


def sem_num_to_text(sem_num: int) -> str:
    """Convert 2 → '2nd Sem'."""
    return f"{_ORDINALS.get(sem_num, str(sem_num))} Sem"


def sem_label_long(sem_num: int) -> str:
    word = _WORD_ORDINALS.get(sem_num, str(sem_num))
    num  = _ORDINALS.get(sem_num, str(sem_num))
    return f"{word}/{num} Semester"


# ──────────────────────────── Subject queries ──────────────────────────────

def get_semesters(table: str = "new_syllabus") -> List[int]:
    """All distinct semester numbers in the given syllabus table."""
    if table not in _VALID_TABLES:
        table = "new_syllabus"
    conn = sqlite3.connect(SUBJECTS_DB)
    try:
        rows = conn.execute(
            f"SELECT DISTINCT semester FROM {table} WHERE semester > 0 ORDER BY semester"
        ).fetchall()
    finally:
        conn.close()
    return [r[0] for r in rows]


def get_subjects(semester_num: int, table: str = "new_syllabus") -> List[Dict]:
    """Subjects for a semester from the given syllabus table."""
    if table not in _VALID_TABLES:
        table = "new_syllabus"
    conn = sqlite3.connect(SUBJECTS_DB)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            f"SELECT course_code, subject_name, subject_type "
            f"FROM {table} WHERE semester=? ORDER BY id",
            (semester_num,),
        ).fetchall()
    finally:
        conn.close()
    return [dict(r) for r in rows]


def get_subject(course_code: str, table: str = "new_syllabus") -> Optional[Dict]:
    """Single subject by course_code from the given syllabus table."""
    if table not in _VALID_TABLES:
        table = "new_syllabus"
    conn = sqlite3.connect(SUBJECTS_DB)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute(
            f"SELECT course_code, subject_name, subject_type, semester "
            f"FROM {table} WHERE course_code=?",
            (course_code,),
        ).fetchone()
    finally:
        conn.close()
    return dict(row) if row else None


def _logo_image(path: str, height_px: int) -> Optional[XLImage]:
    """Load image and scale width proportionally to target height."""
    if not os.path.exists(path):
        logger.warning("Logo not found: %s", path)
        return None
    try:
        img = XLImage(path)
        if img.height:
            img.width = int(img.width * height_px / img.height)
        img.height = height_px
        return img
    except Exception as exc:
        logger.warning("Could not load logo %s: %s", path, exc)
        return None


# ──────────────────────────── Style constants ─────────────────────────────

_THIN  = Side(style="thin",   color="000000")
_MED   = Side(style="medium", color="000000")
_NONE  = Side(style=None)
_BORDER_THIN  = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_BORDER_MED   = Border(left=_MED,  right=_MED,  top=_MED,  bottom=_MED)
_BORDER_BOT   = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_MED)
_BORDER_NONE  = Border(left=_NONE, right=_NONE, top=_NONE, bottom=_NONE)

_HDR_FILL  = PatternFill("solid", fgColor="1F3864")   # dark navy
_ALT_FILL  = PatternFill("solid", fgColor="EEF3FB")   # very light blue
_NO_FILL   = PatternFill("none")

_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=False)
_RIGHT  = Alignment(horizontal="right",  vertical="center")

# Column widths [S.No, Name, Assignment, Attendance, Examination, Total]
_COL_WIDTHS = [5, 28, 13, 13, 15, 10]
_NCOLS = len(_COL_WIDTHS)


def _w(row, col, value, font, align, fill=None, border=None):
    """Write a cell with formatting."""
    cell = row.parent.cell(row.row, col, value)
    cell.font   = font
    cell.alignment = align
    cell.fill   = fill or _NO_FILL
    cell.border = border or _BORDER_THIN
    return cell


def _read_template_header() -> Dict[str, str]:
    """Pull institution-specific text from the template so customisations survive."""
    defaults = {
        "uni":     "Tribhuvan University",
        "faculty": "Faculty of Humanities and Social Sciences",
        "program": "Bachelor in Computer Application (BCA)",
        "campus":  "Campus/College Name: Universal College",
        "code":    "College Code: 361",
        "year":    "Academic Year: 2083",
        "coord":   "Er. Bibek Raj Karki",
    }
    if not os.path.exists(TEMPLATE_FILE):
        return defaults
    try:
        wb = openpyxl.load_workbook(TEMPLATE_FILE, read_only=True, data_only=True)
        ws = wb.active
        def v(addr):
            return str(ws[addr].value or "").strip()
        defaults["uni"]     = v("A1") or defaults["uni"]
        defaults["faculty"] = v("A2") or defaults["faculty"]
        defaults["program"] = v("A3") or defaults["program"]
        defaults["campus"]  = v("A7") or defaults["campus"]
        defaults["code"]    = v("C7") or defaults["code"]
        # Academic year is in A6 as a bare number
        yr = v("A6")
        if yr:
            defaults["year"] = f"Academic Year: {yr}"
        # Coordinator name is embedded in the Name field
        coord_raw = v("E22")           # "Name: Er. Bibek Raj Karki   "
        if coord_raw.startswith("Name:"):
            defaults["coord"] = coord_raw[5:].strip()
        wb.close()
    except Exception as exc:
        logger.warning("Could not read template headers: %s", exc)
    return defaults


# ──────────────────────────── Generation ──────────────────────────────────

def generate_marks_sheet(
    course_code: str,
    subject_name: str,
    semester_num: int,
    batch: str,
    students: List[Dict],
    output_name: Optional[str] = None,
) -> str:
    """Build a clean, print-ready internal marks sheet for one subject.

    Fits on a single A4 landscape page (up to ~50 students via auto-scaling).
    Returns the absolute path of the saved file.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not output_name:
        safe_code = course_code.replace(" ", "_")
        safe_name = "".join(
            c for c in subject_name if c.isalnum() or c in " _-"
        ).strip().replace(" ", "_")
        batch_part = f"_{batch}" if batch else ""
        output_name = f"{safe_code}_{safe_name}{batch_part}.xlsx"

    output_path = os.path.join(OUTPUT_DIR, output_name)
    hdr = _read_template_header()
    lc  = get_column_letter(_NCOLS)   # last column letter = "F"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Internal Marks"

    # ── Column widths ─────────────────────────────────────────────────────
    for i, w in enumerate(_COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Helper: write a full-width merged row ─────────────────────────────
    def full_row(r, text, font, align, fill=None, height=18, border=None):
        ws.merge_cells(f"A{r}:{lc}{r}")
        cell = ws.cell(r, 1, text)
        cell.font      = font
        cell.alignment = align
        cell.fill      = fill or _NO_FILL
        cell.border    = border or _BORDER_THIN
        ws.row_dimensions[r].height = height

    # ── Institution header (rows 1-6) ─────────────────────────────────────
    full_row(1, hdr["uni"],     Font(bold=True, size=16, name="Calibri"), _CENTER, height=26, border=_BORDER_NONE)
    full_row(2, hdr["faculty"], Font(size=11,   name="Calibri"),          _CENTER, height=16, border=_BORDER_NONE)
    full_row(3, hdr["program"], Font(bold=True, size=12, name="Calibri"), _CENTER, height=18, border=_BORDER_NONE)
    full_row(4,
        f"Year/Semester: {sem_label_long(semester_num)}",
        Font(bold=True, size=11, name="Calibri"), _CENTER, height=16, border=_BORDER_NONE)
    full_row(5, "Internal Evaluation - Marks Ledger",
             Font(bold=True, size=13, name="Calibri", underline="single"),
             _CENTER, height=20, border=_BORDER_NONE)
    full_row(6, hdr["year"], Font(size=10, name="Calibri"), _CENTER, height=15, border=_BORDER_NONE)

    # ── Logos (float over rows 1-3) ──────────────────────────────────────
    tu_img = _logo_image(_TU_LOGO_PATH, 70)
    if tu_img:
        tu_img.anchor = "A1"
        ws.add_image(tu_img)

    uni_img = _logo_image(_UNIVERSAL_LOGO_PATH, 70)
    if uni_img:
        uni_img.anchor = "E1"
        ws.add_image(uni_img)

    # ── Campus / College code row (row 7) ─────────────────────────────────
    ws.merge_cells("A7:C7");  ws.merge_cells("D7:F7")
    c7l = ws.cell(7, 1, hdr["campus"])
    c7l.font = Font(bold=True, size=10, name="Calibri"); c7l.alignment = _LEFT; c7l.border = _BORDER_NONE
    c7r = ws.cell(7, 4, hdr["code"])
    c7r.font = Font(bold=True, size=10, name="Calibri"); c7r.alignment = _RIGHT; c7r.border = _BORDER_NONE
    ws.row_dimensions[7].height = 15

    # ── Subject code / name row (row 8) ───────────────────────────────────
    ws.merge_cells("A8:B8");  ws.merge_cells("C8:F8")
    c8l = ws.cell(8, 1, f"Subject Code:  {course_code}")
    c8l.font = Font(bold=True, size=10, name="Calibri"); c8l.alignment = _LEFT; c8l.border = _BORDER_NONE
    c8r = ws.cell(8, 3, f"Subject Name:  {subject_name}")
    c8r.font = Font(bold=True, size=10, name="Calibri"); c8r.alignment = _RIGHT; c8r.border = _BORDER_NONE
    ws.row_dimensions[8].height = 15

    # ── Column header rows (9-10) ─────────────────────────────────────────
    hdr_font  = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
    hdr_font2 = Font(bold=True, color="FFFFFF", size=9,  name="Calibri")
    single_assess = course_code in _SINGLE_ASSESS_SUBJECTS
    cfg = get_marks_config(course_code)

    ws.merge_cells("A9:A10"); ws.merge_cells("B9:B10")

    if single_assess:
        # C-F merged across both header rows; no separate Total column
        ws.merge_cells("C9:F10")
        for col, text in [(1, "S.No."), (2, "Name of Student"),
                          (3, "Internal Assessment\n(100)")]:
            cell = ws.cell(9, col, text)
            cell.font = hdr_font; cell.fill = _HDR_FILL
            cell.alignment = _CENTER; cell.border = _BORDER_THIN
    else:
        ws.merge_cells("C9:E9"); ws.merge_cells("F9:F10")
        for col, text in [(1, "S.No."), (2, "Name of Student"),
                          (3, "Internal Evaluation"), (6, "Total")]:
            cell = ws.cell(9, col, text)
            cell.font = hdr_font; cell.fill = _HDR_FILL
            cell.alignment = _CENTER; cell.border = _BORDER_THIN
        for col, text in [(3, f"Assignment\n({cfg['assignment']})"),
                          (4, f"Attendance\n({cfg['attendance']})"),
                          (5, f"Examination\n({cfg['examination']})")]:
            cell = ws.cell(10, col, text)
            cell.font = hdr_font2; cell.fill = _HDR_FILL
            cell.alignment = _CENTER; cell.border = _BORDER_THIN

    ws.row_dimensions[9].height  = 16
    ws.row_dimensions[10].height = 26

    # ── Student data rows ─────────────────────────────────────────────────
    DATA_START = 11
    n = len(students)
    for i, stu in enumerate(students):
        r   = DATA_START + i
        fill = _ALT_FILL if i % 2 else _NO_FILL
        ws.row_dimensions[r].height = 15

        for col in range(1, _NCOLS + 1):
            ws.cell(r, col).fill      = fill
            ws.cell(r, col).border    = _BORDER_THIN
            ws.cell(r, col).font      = Font(size=10, name="Calibri")
            ws.cell(r, col).alignment = _CENTER

        ws.cell(r, 1).value     = i + 1
        ws.cell(r, 2).value     = stu.get("name", "")
        ws.cell(r, 2).alignment = _LEFT

        if single_assess:
            ws.merge_cells(f"C{r}:F{r}")
            ws.cell(r, 3).value = int(stu.get("total", 0))
        else:
            ws.cell(r, 3).value = int(stu.get("assignment",  0))
            ws.cell(r, 4).value = int(stu.get("attendance",  0))
            ws.cell(r, 5).value = int(stu.get("examination", 0))
            ws.cell(r, 6).value = int(stu.get("total",       0))
            ws.cell(r, 6).font  = Font(bold=True, size=10, name="Calibri")

    # ── Signature section (no borders) ───────────────────────────────────────
    def sig_row(r, left_text, right_text, bold=False, height=14):
        ws.merge_cells(f"A{r}:C{r}"); ws.merge_cells(f"D{r}:F{r}")
        lc_ = ws.cell(r, 1, left_text)
        rc_ = ws.cell(r, 4, right_text)
        for cell in (lc_, rc_):
            cell.font      = Font(bold=bold, size=10, name="Calibri")
            cell.border    = _BORDER_NONE
        lc_.alignment = _LEFT
        rc_.alignment = _LEFT
        ws.row_dimensions[r].height = height

    sig = DATA_START + n
    ws.row_dimensions[sig].height = 14   # gap row

    sig += 1
    sig_row(sig, "Subject Teacher", "Program Coordinator", bold=True, height=16)

    for _ in range(3):                   # blank space for signatures
        sig += 1
        ws.row_dimensions[sig].height = 13

    sig += 1
    sig_row(sig, "Signature: ___________________", "Signature: ___________________")

    sig += 1
    sig_row(sig, "Name: ", f"Name: {hdr['coord']}")

    sig += 1
    sig_row(sig, "Date: ", "Date: ")

    last_row = sig

    # ── Print / page settings ─────────────────────────────────────────────
    ws.print_area = f"A1:{lc}{last_row}"

    ws.page_setup.paperSize   = 9            # A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth  = 1            # fit all columns on one page
    ws.page_setup.fitToHeight = 1            # fit all rows on one page

    # fitToPage lives on sheet_properties, not page_setup
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    ws.page_margins.left   = 0.5
    ws.page_margins.right  = 0.5
    ws.page_margins.top    = 0.6
    ws.page_margins.bottom = 0.6
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.3

    ws.print_options.horizontalCentered = True

    wb.save(output_path)
    logger.info("Marks sheet saved: %s", output_path)
    return output_path
