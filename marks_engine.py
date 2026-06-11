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

from config import TEMPLATE_DIR, OUTPUT_MARKS_DIR as OUTPUT_DIR, DATA_DIR, NEPALI_YEAR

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

# 4-year BCA programme: Year 1→Sem 1-2, Year 2→Sem 3-4, Year 3→Sem 5-6, Year 4→Sem 7-8
SEM_TO_YEAR:  Dict[int, int]        = {1:1, 2:1, 3:2, 4:2, 5:3, 6:3, 7:4, 8:4}
YEAR_TO_SEMS: Dict[int, tuple]      = {1:(1,2), 2:(3,4), 3:(5,6), 4:(7,8)}

# Subjects that use a single Internal Assessment (100) column instead of the
# standard Assignment / Attendance / Examination breakdown
_SINGLE_ASSESS_SUBJECTS = {"BCA 106"}

# Subject types that use the viva/practical assessment template (Project & Internship)
_VIVA_SUBJECT_TYPES = {"Project", "Internship"}

# Default max marks per component
_DEFAULT_MARKS = {"assignment": 5, "attendance": 5, "examination": 10, "total": 20}

# Per-subject overrides — add any subject with non-standard marks ranges here
_CUSTOM_MARKS = {
    "CACS203": {"assignment": 10, "attendance": 10, "examination": 20, "total": 40},
}

# Viva/practical assessment marks (Documentation, Presentation & Viva, Level of Work Done)
# Reuses existing DB columns: assignment→documentation, attendance→presentation_viva,
# examination→level_of_work
_VIVA_MARKS = {"documentation": 10, "presentation_viva": 5, "level_of_work": 5, "total": 20}

# Column widths for viva sheet [S.No, Name, Documentation, Pres&Viva, LevelOfWork, Total]
_VIVA_COL_WIDTHS = [5, 28, 16, 14, 14, 10]

# Map student.semester text → integer (handles "2nd Sem", "2nd", "2", etc.)
_SEM_TEXT_TO_NUM = {
    **{f"{o} Sem": n for n, o in _ORDINALS.items()},
    **{f"{o} Semester": n for n, o in _ORDINALS.items()},
    **{str(n): n for n in range(1, 9)},
}


def is_single_assessment(course_code: str) -> bool:
    """Return True if the subject uses a single Internal Assessment (100) column."""
    return course_code in _SINGLE_ASSESS_SUBJECTS


def is_viva_subject(course_code: str, table: str = "new_syllabus") -> bool:
    """Return True if the subject is Project or Internship type (uses viva/practical template)."""
    subj = get_subject(course_code, table)
    return subj is not None and subj.get("subject_type", "") in _VIVA_SUBJECT_TYPES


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


def sem_to_year(sem_num: int) -> int:
    """Return year number (1–4) for a semester number (1–8)."""
    return SEM_TO_YEAR.get(sem_num, (sem_num + 1) // 2)


def year_sem_label(sem_num: int) -> str:
    """Full report label: '1st Year / 1st Semester'."""
    yr = sem_to_year(sem_num)
    return (f"{_ORDINALS.get(yr,  str(yr))}  Year"
            f" / {_ORDINALS.get(sem_num, str(sem_num))} Semester")


def sem_display_label(sem_num: int) -> str:
    """Short dropdown label shown in the GUI: 'Yr 1 – Sem 1'."""
    return f"Yr {sem_to_year(sem_num)} – Sem {sem_num}"


def expected_batch_for_semester(sem_num: int, bs_year: int = NEPALI_YEAR) -> int:
    """Admission batch year that should be in sem_num during the given B.S. year.

    Yr 1 (Sems 1-2) → bs_year, Yr 2 (Sems 3-4) → bs_year-1, etc.
    """
    return bs_year - (sem_to_year(sem_num) - 1)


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
        "year":    f"Academic Year: {NEPALI_YEAR}",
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
        f"Year/Semester: {year_sem_label(semester_num)}",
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
        # Fix merged-cell borders: apply border to A10, B10 so the bottom
        # edge of the A9:A10 and B9:B10 merged ranges renders in Excel
        for col in (1, 2):
            ws.cell(10, col).border = _BORDER_THIN
            ws.cell(10, col).fill   = _HDR_FILL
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
        # Fix merged-cell borders: apply border to A10, B10, F10 so the
        # bottom edge of A9:A10, B9:B10, F9:F10 merged ranges renders in Excel
        for col in (1, 2, 6):
            ws.cell(10, col).border = _BORDER_THIN
            ws.cell(10, col).fill   = _HDR_FILL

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


# ──────────────────────── Viva / Practical Combined Sheet ─────────────────

def generate_viva_attend_sheet(
    course_code: str,
    subject_name: str,
    semester_num: int,
    batch: str,
    students: List[Dict],
    is_project: bool = True,
    subject_teacher_name: str = "",
    subject_expert_name: str = "",
    output_name: Optional[str] = None,
) -> str:
    """Generate a combined Excel workbook with two sheets matching viva template.

    Sheet 1 – Practical Marks  (Documentation/Pres&Viva/Level for project,
                                 Practical/Lab Report/Viva for normal)
    Sheet 2 – Attendance Register (S.No, Name, Signature, Remarks)
    Both sheets print-ready on A4 portrait, formatting matched to template.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not output_name:
        prefix    = "Project" if is_project else "Viva"
        safe_code = course_code.replace(" ", "_")
        safe_name = "".join(
            c for c in subject_name if c.isalnum() or c in " _-"
        ).strip().replace(" ", "_")
        batch_part = f"_{batch}" if batch else ""
        output_name = f"{prefix}_Marks_Attend_{safe_code}_{safe_name}{batch_part}.xlsx"

    output_path = os.path.join(OUTPUT_DIR, output_name)
    hdr = _read_template_header()

    year_val = str(batch) if batch else hdr["year"].split(":")[-1].strip()
    sem_text = year_sem_label(semester_num)

    # Column widths from template (exact values)
    if is_project:
        m_widths = [4.81, 21.54, 15.45, 12.73, 13.18, 10.81]
        a_widths = [6.81, 31.91, 20.54, 15.81]
    else:
        m_widths = [4.81, 24.09, 14.18, 14.09, 14.73, 17.82]
        a_widths = [6.81, 32.73, 25.0,  19.45]

    # Local cell helpers (no fill, black text)
    def _fw(ws, r, lc, txt, font, align, h):
        ws.merge_cells(f"A{r}:{lc}{r}")
        c = ws.cell(r, 1, txt)
        c.font = font; c.alignment = align
        c.border = _BORDER_NONE; c.fill = _NO_FILL
        ws.row_dimensions[r].height = h

    def _pc(ws, r, col, txt, font, align, bdr=_BORDER_NONE):
        c = ws.cell(r, col, txt)
        c.font = font; c.alignment = align; c.border = bdr; c.fill = _NO_FILL
        return c

    def _hc(ws, r, col, txt, font):
        c = ws.cell(r, col, txt)
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER_THIN; c.fill = _HDR_FILL
        return c

    _AL = Alignment(horizontal="left",  vertical="center")
    _AR = Alignment(horizontal="right", vertical="center")
    _AC = Alignment(horizontal="center", vertical="center", wrap_text=True)

    wb = openpyxl.Workbook()

    # ══════════════════════════════════════════════════════════════════════
    # SHEET 1 — PRACTICAL MARKS
    # ══════════════════════════════════════════════════════════════════════
    ws_m = wb.active
    ws_m.title = "Practical Marks"
    lc_m = "F"

    for i, w in enumerate(m_widths, 1):
        ws_m.column_dimensions[get_column_letter(i)].width = w

    # Rows 1-3: institution header — matches internal marks generator
    _fw(ws_m, 1, lc_m, hdr["uni"],     Font(bold=True, size=16, name="Calibri"), _AC, 26)
    _fw(ws_m, 2, lc_m, hdr["faculty"], Font(size=11,             name="Calibri"), _AC, 16)
    _fw(ws_m, 3, lc_m, hdr["program"], Font(bold=True, size=12, name="Calibri"), _AC, 18)

    tu_img_m  = _logo_image(_TU_LOGO_PATH,        70)
    uni_img_m = _logo_image(_UNIVERSAL_LOGO_PATH, 70)
    if tu_img_m:  tu_img_m.anchor  = "A1"; ws_m.add_image(tu_img_m)
    if uni_img_m: uni_img_m.anchor = "E1"; ws_m.add_image(uni_img_m)

    # Row 4: Year/Semester
    if is_project:
        ws_m.merge_cells("B4:F4")
        _pc(ws_m, 4, 2, f"Year/Semester: {sem_text}",
            Font(bold=True, size=11, name="Calibri"), _AC)
    else:
        _pc(ws_m, 4, 3, "Year/Semester:",
            Font(bold=True, size=11, name="Calibri"), _AL)
        _pc(ws_m, 4, 4, sem_text,
            Font(bold=True, size=11, name="Calibri"), _AL)
    ws_m.row_dimensions[4].height = 16

    # Row 5: title (bold, underlined — matches internal marks)
    _fw(ws_m, 5, lc_m, "Practical Assessment - Marks Ledger",
        Font(bold=True, size=13, name="Calibri", underline="single"), _AC, 20)
    # Row 6: academic year
    _fw(ws_m, 6, lc_m, year_val, Font(size=10, name="Calibri"), _AC, 15)

    # Rows 7-8: campus/code and subject — matches internal marks generator
    ws_m.merge_cells("A7:C7"); ws_m.merge_cells("D7:F7")
    _pc(ws_m, 7, 1, hdr["campus"], Font(bold=True, size=10, name="Calibri"), _AL)
    _pc(ws_m, 7, 4, hdr["code"],   Font(bold=True, size=10, name="Calibri"), _AR)
    ws_m.row_dimensions[7].height = 15

    ws_m.merge_cells("A8:B8"); ws_m.merge_cells("C8:F8")
    _pc(ws_m, 8, 1, f"Subject Code:  {course_code}",
        Font(bold=True, size=10, name="Calibri"), _AL)
    _pc(ws_m, 8, 3, f"Subject Name:  {subject_name}",
        Font(bold=True, size=10, name="Calibri"), _AR)
    ws_m.row_dimensions[8].height = 15

    # Rows 9-10: table column headers (no fill, black text)
    ws_m.merge_cells("A9:A10"); ws_m.merge_cells("B9:B10")

    if is_project:
        hf9  = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
        hf10 = Font(bold=True, color="FFFFFF", size=9,  name="Calibri")
        ws_m.merge_cells("C9:E9"); ws_m.merge_cells("F9:F10")
        for col, txt in [(1, "S.NO"), (2, "STUDENT'S NAME "),
                         (3, "PRACTICAL ASSESSMENT"), (6, "Total\n[20]")]:
            _hc(ws_m, 9, col, txt, hf9)
        for col, txt in [(3, "Documentation\n[10]"),
                         (4, "Presentation and Viva\n[5]"),
                         (5, "Level Of Work Done\n[5]")]:
            _hc(ws_m, 10, col, txt, hf10)
        for col in (1, 2, 6):
            ws_m.cell(10, col).border = _BORDER_THIN
            ws_m.cell(10, col).fill   = _HDR_FILL
        ws_m.row_dimensions[9].height  = 16
        ws_m.row_dimensions[10].height = 42.0
    else:
        hf9  = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
        hf10 = Font(bold=True, color="FFFFFF", size=9,  name="Calibri")
        ws_m.merge_cells("C9:F9")
        for col, txt in [(1, "S.NO"), (2, "STUDENT'S NAME "),
                         (3, "PRACTICAL ASSESSMENT")]:
            _hc(ws_m, 9, col, txt, hf9)
        for col, txt in [(3, "Practical [10]"), (4, "Lab Report [5]"),
                         (5, "Viva [5]"),        (6, "Total  [20]")]:
            _hc(ws_m, 10, col, txt, hf10)
        for col in (1, 2):
            ws_m.cell(10, col).border = _BORDER_THIN
            ws_m.cell(10, col).fill   = _HDR_FILL
        ws_m.row_dimensions[9].height  = 16
        ws_m.row_dimensions[10].height = 28.0

    # Student rows — alternating fill; marks cols empty (filled manually during viva)
    DATA_M = 11
    n = len(students)
    st_h = 24.0 if is_project else 15
    for i, stu in enumerate(students):
        r    = DATA_M + i
        fill = _ALT_FILL if i % 2 else _NO_FILL
        ws_m.row_dimensions[r].height = st_h
        for col in range(1, 7):
            ws_m.cell(r, col).border    = _BORDER_THIN
            ws_m.cell(r, col).fill      = fill
            ws_m.cell(r, col).font      = Font(size=10, name="Calibri")
            ws_m.cell(r, col).alignment = _AC
        ws_m.cell(r, 1).value     = i + 1
        ws_m.cell(r, 2).value     = stu.get("name", "")
        ws_m.cell(r, 2).alignment = _AL

    # Signature — A:C (teacher) + D:F (expert), merged, matching internal marks
    sig_m = DATA_M + n
    ws_m.row_dimensions[sig_m].height = 14   # gap

    def _msig(r, left_txt, right_txt, bold=False, height=14):
        ws_m.merge_cells(f"A{r}:C{r}"); ws_m.merge_cells(f"D{r}:F{r}")
        lc_ = ws_m.cell(r, 1, left_txt)
        rc_ = ws_m.cell(r, 4, right_txt)
        for cell in (lc_, rc_):
            cell.font = Font(bold=bold, size=10, name="Calibri"); cell.border = _BORDER_NONE
        lc_.alignment = _AL; rc_.alignment = _AL
        ws_m.row_dimensions[r].height = height

    sig_m += 1; _msig(sig_m, "Internal Subject Teacher", "Subject Expert", bold=True, height=16)
    for _ in range(3):
        sig_m += 1; ws_m.row_dimensions[sig_m].height = 12
    sig_m += 1; _msig(sig_m, "Signature: ___________________", "Signature: ___________________")
    sig_m += 1; _msig(sig_m, f"Name:  {subject_teacher_name}", f"Name:  {subject_expert_name}")
    sig_m += 1; _msig(sig_m, "Designation:", "Designation:")
    sig_m += 1; _msig(sig_m, "Date: ", "Date: ")
    last_m = sig_m

    # Print settings — marks sheet
    ws_m.print_area = f"A1:{lc_m}{last_m}"
    ws_m.page_setup.paperSize   = 9
    ws_m.page_setup.orientation = "portrait"
    ws_m.page_setup.fitToWidth  = 1
    ws_m.page_setup.fitToHeight = 1
    ws_m.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws_m.page_margins.left   = 0.5
    ws_m.page_margins.right  = 0.5
    ws_m.page_margins.top    = 0.6
    ws_m.page_margins.bottom = 0.6
    ws_m.page_margins.header = 0.3
    ws_m.page_margins.footer = 0.3
    ws_m.print_options.horizontalCentered = True

    # ══════════════════════════════════════════════════════════════════════
    # SHEET 2 — ATTENDANCE REGISTER
    # ══════════════════════════════════════════════════════════════════════
    ws_a = wb.create_sheet("Attendance")
    lc_a = "D"

    for i, w in enumerate(a_widths, 1):
        ws_a.column_dimensions[get_column_letter(i)].width = w

    def _afw(r, txt, font, align, h):
        _fw(ws_a, r, lc_a, txt, font, align, h)

    # Rows 1-3: institution header — matches internal marks generator
    _afw(1, hdr["uni"],     Font(bold=True, size=16, name="Calibri"), _AC, 26)
    _afw(2, hdr["faculty"], Font(size=11,             name="Calibri"), _AC, 16)
    _afw(3, hdr["program"], Font(bold=True, size=12, name="Calibri"), _AC, 18)

    tu_img_a  = _logo_image(_TU_LOGO_PATH,        70)
    uni_img_a = _logo_image(_UNIVERSAL_LOGO_PATH, 70)
    if tu_img_a:  tu_img_a.anchor  = "A1"; ws_a.add_image(tu_img_a)
    if uni_img_a: uni_img_a.anchor = "C1"; ws_a.add_image(uni_img_a)

    _afw(4, f"Year/Semester: {sem_text}",
         Font(bold=True, size=11, name="Calibri"), _AC, 16)
    _afw(5, "Practical Assessment - Attendance Sheet",
         Font(bold=True, size=13, name="Calibri", underline="single"), _AC, 20)
    _afw(6, year_val, Font(size=10, name="Calibri"), _AC, 15)

    # Rows 7-8: campus/code and subject — matches internal marks generator
    ws_a.merge_cells("A7:B7"); ws_a.merge_cells("C7:D7")
    _pc(ws_a, 7, 1, hdr["campus"], Font(bold=True, size=10, name="Calibri"), _AL)
    _pc(ws_a, 7, 3, hdr["code"],   Font(bold=True, size=10, name="Calibri"), _AR)
    ws_a.row_dimensions[7].height = 15

    ws_a.merge_cells("A8:B8"); ws_a.merge_cells("C8:D8")
    _pc(ws_a, 8, 1, f"Subject Code:  {course_code}",
        Font(bold=True, size=10, name="Calibri"), _AL)
    _pc(ws_a, 8, 3, f"Subject Name:  {subject_name}",
        Font(bold=True, size=10, name="Calibri"), _AR)
    ws_a.row_dimensions[8].height = 15

    # Rows 9-10: table headers — navy fill + white text
    ws_a.merge_cells("A9:A10"); ws_a.merge_cells("B9:B10")
    ws_a.merge_cells("C9:D9")
    hfa = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
    for col, txt in [(1, "S.NO"), (2, "STUDENT'S NAME "),
                     (3, "PRACTICAL ASSESSMENT")]:
        _hc(ws_a, 9, col, txt, hfa)
    sig_lbl = "Signature" if is_project else "SIGNATURE"
    rem_lbl = "Remarks"   if is_project else "REMARKS"
    _hc(ws_a, 10, 3, sig_lbl, hfa)
    _hc(ws_a, 10, 4, rem_lbl, hfa)
    for col in (1, 2):
        ws_a.cell(10, col).border = _BORDER_THIN
        ws_a.cell(10, col).fill   = _HDR_FILL
    ws_a.row_dimensions[9].height  = 16
    ws_a.row_dimensions[10].height = 26

    # Student rows — alternating fill
    DATA_A = 11
    ast_h = 24.0 if is_project else 15
    for i, stu in enumerate(students):
        r    = DATA_A + i
        fill = _ALT_FILL if i % 2 else _NO_FILL
        ws_a.row_dimensions[r].height = ast_h
        for col in range(1, 5):
            ws_a.cell(r, col).border    = _BORDER_THIN
            ws_a.cell(r, col).fill      = fill
            ws_a.cell(r, col).font      = Font(size=10, name="Calibri")
            ws_a.cell(r, col).alignment = _AC
        ws_a.cell(r, 1).value     = i + 1
        ws_a.cell(r, 2).value     = stu.get("name", "")
        ws_a.cell(r, 2).alignment = _AL

    # Signature — A:B (teacher) + C:D (expert), merged
    sig_a = DATA_A + n
    ws_a.row_dimensions[sig_a].height = 14   # gap

    def _asig(r, left_txt, right_txt, bold=False, height=14):
        ws_a.merge_cells(f"A{r}:B{r}"); ws_a.merge_cells(f"C{r}:D{r}")
        lc_ = ws_a.cell(r, 1, left_txt)
        rc_ = ws_a.cell(r, 3, right_txt)
        for cell in (lc_, rc_):
            cell.font = Font(bold=bold, size=10, name="Calibri"); cell.border = _BORDER_NONE
        lc_.alignment = _AL; rc_.alignment = _AL
        ws_a.row_dimensions[r].height = height

    sig_a += 1; _asig(sig_a, "Internal Subject Teacher", "Subject Expert", bold=True, height=16)
    for _ in range(3):
        sig_a += 1; ws_a.row_dimensions[sig_a].height = 12
    sig_a += 1; _asig(sig_a, "Signature: ___________________", "Signature: ___________________")
    sig_a += 1; _asig(sig_a, f"Name:  {subject_teacher_name}", f"Name:  {subject_expert_name}")
    sig_a += 1; _asig(sig_a, "Designation:", "Designation:")
    sig_a += 1; _asig(sig_a, "Date: ", "Date: ")
    last_a = sig_a

    # Print settings — attendance sheet
    ws_a.print_area = f"A1:{lc_a}{last_a}"
    ws_a.page_setup.paperSize   = 9
    ws_a.page_setup.orientation = "portrait"
    ws_a.page_setup.fitToWidth  = 1
    ws_a.page_setup.fitToHeight = 1
    ws_a.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws_a.page_margins.left   = 0.5
    ws_a.page_margins.right  = 0.5
    ws_a.page_margins.top    = 0.6
    ws_a.page_margins.bottom = 0.6
    ws_a.page_margins.header = 0.3
    ws_a.page_margins.footer = 0.3
    ws_a.print_options.horizontalCentered = True

    wb.save(output_path)
    logger.info("Viva+Attend sheet saved (%d students): %s", n, output_path)
    return output_path


def _wcell(ws, row, col, value, font, align, border):
    """Write a plain (non-header) cell."""
    c = ws.cell(row, col, value)
    c.font = font; c.alignment = align; c.border = border


def _hcell(ws, row, col, text, font):
    """Write a header cell (navy fill, thin border, center-aligned)."""
    c = ws.cell(row, col, text)
    c.font = font; c.fill = _HDR_FILL
    c.alignment = _CENTER; c.border = _BORDER_THIN


# ──────────────────────── Viva / Practical Sheet ──────────────────────────

def generate_viva_sheet(
    course_code: str,
    subject_name: str,
    semester_num: int,
    batch: str,
    students: List[Dict],
    subject_teacher_name: str = "",
    subject_expert_name: str = "",
    output_name: Optional[str] = None,
) -> str:
    """Build a practical-assessment (viva) marks sheet for Project/Internship subjects.

    DB column mapping reused without schema change:
      assignment  → Documentation  (max 10)
      attendance  → Presentation & Viva (max 5)
      examination → Level of Work Done  (max 5)
    Returns the absolute path of the saved file.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not output_name:
        safe_code = course_code.replace(" ", "_")
        safe_name = "".join(
            c for c in subject_name if c.isalnum() or c in " _-"
        ).strip().replace(" ", "_")
        batch_part = f"_{batch}" if batch else ""
        output_name = f"Viva_{safe_code}_{safe_name}{batch_part}.xlsx"

    output_path = os.path.join(OUTPUT_DIR, output_name)
    hdr = _read_template_header()
    ncols = len(_VIVA_COL_WIDTHS)
    lc    = get_column_letter(ncols)   # "F"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Practical Assessment"

    # ── Column widths ─────────────────────────────────────────────────────
    for i, w in enumerate(_VIVA_COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def full_row(r, text, font, align, fill=None, height=18, border=None):
        ws.merge_cells(f"A{r}:{lc}{r}")
        cell = ws.cell(r, 1, text)
        cell.font      = font
        cell.alignment = align
        cell.fill      = fill or _NO_FILL
        cell.border    = border or _BORDER_THIN
        ws.row_dimensions[r].height = height

    # ── Institution header (rows 1-3) ─────────────────────────────────────
    full_row(1, hdr["uni"],     Font(bold=True, size=16, name="Calibri"), _CENTER, height=26, border=_BORDER_NONE)
    full_row(2, hdr["faculty"], Font(size=11,   name="Calibri"),          _CENTER, height=16, border=_BORDER_NONE)
    full_row(3, hdr["program"], Font(bold=True, size=12, name="Calibri"), _CENTER, height=18, border=_BORDER_NONE)

    # ── Logos ────────────────────────────────────────────────────────────
    tu_img = _logo_image(_TU_LOGO_PATH, 70)
    if tu_img:
        tu_img.anchor = "A1"
        ws.add_image(tu_img)
    uni_img = _logo_image(_UNIVERSAL_LOGO_PATH, 70)
    if uni_img:
        uni_img.anchor = "E1"
        ws.add_image(uni_img)

    # ── Year/Semester (row 4) ─────────────────────────────────────────────
    ws.merge_cells("A4:B4"); ws.merge_cells("C4:F4")
    c4l = ws.cell(4, 1, "Year/Semester:")
    c4l.font = Font(bold=True, size=10, name="Calibri"); c4l.alignment = _RIGHT; c4l.border = _BORDER_NONE
    c4r = ws.cell(4, 3, year_sem_label(semester_num))
    c4r.font = Font(size=10, name="Calibri"); c4r.alignment = _LEFT; c4r.border = _BORDER_NONE
    ws.row_dimensions[4].height = 15

    # ── Title (row 5) ─────────────────────────────────────────────────────
    full_row(5, "Practical Assessment - Marks Ledger",
             Font(bold=True, size=13, name="Calibri", underline="single"),
             _CENTER, height=20, border=_BORDER_NONE)

    # ── Academic year (row 6) ─────────────────────────────────────────────
    full_row(6, hdr["year"], Font(size=10, name="Calibri"), _CENTER, height=15, border=_BORDER_NONE)

    # ── Campus / College code (row 7) ─────────────────────────────────────
    ws.merge_cells("A7:C7"); ws.merge_cells("D7:F7")
    c7l = ws.cell(7, 1, hdr["campus"])
    c7l.font = Font(bold=True, size=10, name="Calibri"); c7l.alignment = _LEFT; c7l.border = _BORDER_NONE
    c7r = ws.cell(7, 4, hdr["code"])
    c7r.font = Font(bold=True, size=10, name="Calibri"); c7r.alignment = _RIGHT; c7r.border = _BORDER_NONE
    ws.row_dimensions[7].height = 15

    # ── Subject code / name (row 8) ───────────────────────────────────────
    ws.merge_cells("A8:B8"); ws.merge_cells("C8:F8")
    c8l = ws.cell(8, 1, f"Subject Code:  {course_code}")
    c8l.font = Font(bold=True, size=10, name="Calibri"); c8l.alignment = _LEFT; c8l.border = _BORDER_NONE
    c8r = ws.cell(8, 3, f"Subject Name:  {subject_name}")
    c8r.font = Font(bold=True, size=10, name="Calibri"); c8r.alignment = _RIGHT; c8r.border = _BORDER_NONE
    ws.row_dimensions[8].height = 15

    # ── Column header rows (9-10) ─────────────────────────────────────────
    hdr_font  = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
    hdr_font2 = Font(bold=True, color="FFFFFF", size=9,  name="Calibri")

    ws.merge_cells("A9:A10"); ws.merge_cells("B9:B10")
    ws.merge_cells("C9:E9");  ws.merge_cells("F9:F10")

    for col, text in [
        (1, "S.No."),
        (2, "Student's Name"),
        (3, "Practical Assessment"),
        (6, f"Total\n({_VIVA_MARKS['total']})"),
    ]:
        cell = ws.cell(9, col, text)
        cell.font = hdr_font; cell.fill = _HDR_FILL
        cell.alignment = _CENTER; cell.border = _BORDER_THIN

    for col, text in [
        (3, f"Documentation\n({_VIVA_MARKS['documentation']})"),
        (4, f"Presentation & Viva\n({_VIVA_MARKS['presentation_viva']})"),
        (5, f"Level of Work Done\n({_VIVA_MARKS['level_of_work']})"),
    ]:
        cell = ws.cell(10, col, text)
        cell.font = hdr_font2; cell.fill = _HDR_FILL
        cell.alignment = _CENTER; cell.border = _BORDER_THIN

    # Fix merged-cell bottom-border rendering for A9:A10, B9:B10, F9:F10
    for col in (1, 2, 6):
        ws.cell(10, col).border = _BORDER_THIN
        ws.cell(10, col).fill   = _HDR_FILL

    ws.row_dimensions[9].height  = 16
    ws.row_dimensions[10].height = 42

    # ── Student data rows ─────────────────────────────────────────────────
    DATA_START = 11
    n = len(students)
    for i, stu in enumerate(students):
        r    = DATA_START + i
        fill = _ALT_FILL if i % 2 else _NO_FILL
        ws.row_dimensions[r].height = 24

        for col in range(1, ncols + 1):
            ws.cell(r, col).fill      = fill
            ws.cell(r, col).border    = _BORDER_THIN
            ws.cell(r, col).font      = Font(size=10, name="Calibri")
            ws.cell(r, col).alignment = _CENTER

        ws.cell(r, 1).value     = i + 1
        ws.cell(r, 2).value     = stu.get("name", "")
        ws.cell(r, 2).alignment = _LEFT
        ws.cell(r, 3).value     = int(stu.get("assignment",  0))  # documentation
        ws.cell(r, 4).value     = int(stu.get("attendance",  0))  # presentation & viva
        ws.cell(r, 5).value     = int(stu.get("examination", 0))  # level of work done
        ws.cell(r, 6).value     = int(stu.get("total",       0))
        ws.cell(r, 6).font      = Font(bold=True, size=10, name="Calibri")

    # ── Signature section ─────────────────────────────────────────────────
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
    sig_row(sig, "Internal Subject Teacher", "Subject Expert", bold=True, height=16)

    for _ in range(3):
        sig += 1
        ws.row_dimensions[sig].height = 13

    sig += 1
    sig_row(sig, "Signature: ___________________", "Signature: ___________________")
    sig += 1
    sig_row(sig, f"Name: {subject_teacher_name}", f"Name: {subject_expert_name}")
    sig += 1
    sig_row(sig, "Date: ", "Date: ")

    last_row = sig

    # ── Print / page settings ─────────────────────────────────────────────
    ws.print_area = f"A1:{lc}{last_row}"
    ws.page_setup.paperSize   = 9
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left   = 0.5
    ws.page_margins.right  = 0.5
    ws.page_margins.top    = 0.6
    ws.page_margins.bottom = 0.6
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.3
    ws.print_options.horizontalCentered = True

    wb.save(output_path)
    logger.info("Viva sheet saved: %s", output_path)
    return output_path
