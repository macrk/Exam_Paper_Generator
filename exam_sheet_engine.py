"""
exam_sheet_engine.py – Generate A4 print-ready exam marks sheet DOCX files.
Supports Mid-term and Pre-Board exam types for distribution to teachers.
All content fits on one A4 page for classes up to ~71 students via dynamic sizing.
"""
import math
import os
import logging
from typing import List, Dict, Optional, Tuple

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from config import OUTPUT_EXAM_DIR as OUTPUT_DIR

logger = logging.getLogger(__name__)

_LOGO_DIR  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo")
_TU_LOGO   = os.path.join(_LOGO_DIR, "tulogo.png")
_UNIV_LOGO = os.path.join(_LOGO_DIR, "Universal Logo.png")

EXAM_TYPES = ["Mid-term", "Pre-Board"]

# A4 portrait usable area with 0.49" margins (in points, 1"=72pt)
_USABLE_PT = (11.69 - 0.49 * 2) * 72   # ≈ 771 pt

# 5 columns: S.No | Student Name | Student ID | Obtained Marks | Remarks
# (removed the empty column that was between Obtained Marks and Remarks)
# Width of removed column (880 twips) is added to Obtained Marks.
_COL_W   = [1164, 2589, 1311, 2218, 2144]
_TOTAL_W = sum(_COL_W)   # 9426 twips ≈ 6.55"

# Colors
_NAVY  = "1F3864"
_ALT   = "EEF3FB"
_LGREY = "D9E1F2"
_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
_DKRED = RGBColor(0x8B, 0x00, 0x00)

# ── Height budget (fixed overhead that does not grow with student count) ──────
# Each _spacer_para(doc, S) renders as S pt (space_before) + S pt (line) = 2S pt
_SPACER_PT = 2.0   # → 4 pt per spacer paragraph

_HDR_PT = (
    52          # logo row
    + 18        # "Universal College, Maitidevi, Kathmandu"
    + 20        # exam title row (with border)
    + 4 * 14    # 4 metadata rows
    + 17        # column-header row
)  # = 163 pt

_FTR_PT = (
    14              # footer row (Total Students / Pass Mark)
    + _SPACER_PT * 2  # spacer before signature (space_before + line)
    + 14 + 46       # signature: label row + content row
)  # = 78 pt


def _row_sizing(n: int) -> Tuple[float, float]:
    """Return (row_height_pt, font_pt) for student rows given count n.

    Uses floor-rounding so n × row_h never exceeds the available budget.
    Supports up to ~71 students on one A4 page at the 7.5 pt minimum.
    Rows expand up to 20 pt for small classes, giving a loose / airy feel.
    """
    available = _USABLE_PT - _HDR_PT - _FTR_PT   # ≈ 530 pt
    if n == 0:
        return 20.0, 11.0
    raw = available / n
    rh = math.floor(max(7.5, min(20.0, raw)) * 10) / 10
    fs = math.floor(max(7.5, min(11.0, rh - 3.5)) * 10) / 10
    return rh, fs


# ─────────────────────────── Low-level XML helpers ──────────────────────────

def _set_row_height(row, height_pt: float, exact: bool = True) -> None:
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    for el in trPr.findall(qn("w:trHeight")):
        trPr.remove(el)
    trH = OxmlElement("w:trHeight")
    trH.set(qn("w:val"), str(int(height_pt * 20)))   # pt → twips
    if exact:
        trH.set(qn("w:hRule"), "exact")
    trPr.append(trH)


def _cell_borders(cell, top=True, bottom=True, left=True, right=True,
                  sz: int = 4, color: str = "000000") -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for el in tcPr.findall(qn("w:tcBorders")):
        tcPr.remove(el)
    bdr = OxmlElement("w:tcBorders")
    for side, show in [("top", top), ("bottom", bottom),
                       ("left", left), ("right", right)]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single" if show else "nil")
        if show:
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:color"), color)
        bdr.append(el)
    tcPr.append(bdr)


def _cell_bg(cell, hex_color: str) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for el in tcPr.findall(qn("w:shd")):
        tcPr.remove(el)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _cell_vAlign(cell, align: str = "center") -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for el in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(el)
    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), align)
    tcPr.append(va)


def _cell_margins(cell, top: int = 0, bottom: int = 0,
                  left: int = 72, right: int = 72) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for el in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(el)
    mar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom),
                      ("left", left), ("right", right)]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _write(cell, text: str, bold: bool = False, size: float = 9,
           align=WD_ALIGN_PARAGRAPH.CENTER, color: Optional[RGBColor] = None,
           italic: bool = False, underline: bool = False) -> None:
    para = cell.paragraphs[0]
    para.clear()
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after  = Pt(0)
    para.paragraph_format.line_spacing = Pt(size * 1.1)
    para.alignment = align
    if text:
        run = para.add_run(text)
        run.bold      = bold
        run.italic    = italic
        run.underline = underline
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        if color:
            run.font.color.rgb = color


def _add_image(cell, path: str, height_inches: float,
               align=WD_ALIGN_PARAGRAPH.CENTER) -> None:
    if not os.path.exists(path):
        return
    try:
        para = cell.paragraphs[0]
        para.clear()
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after  = Pt(0)
        para.alignment = align
        para.add_run().add_picture(path, height=Inches(height_inches))
    except Exception as exc:
        logger.warning("Could not add image %s: %s", path, exc)


def _tbl_setup(table, col_widths) -> None:
    """Set table total width and tblGrid column definitions."""
    tbl_el = table._tbl
    for el in tbl_el.findall(qn("w:tblGrid")):
        tbl_el.remove(el)
    grid = OxmlElement("w:tblGrid")
    for w in col_widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        grid.append(gc)
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    if tbl_pr is not None:
        tbl_pr.addnext(grid)
    else:
        tbl_el.insert(0, grid)
    tbl_pr = tbl_el.tblPr
    for el in tbl_pr.findall(qn("w:tblW")):
        tbl_pr.remove(el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(sum(col_widths)))
    tblW.set(qn("w:type"), "dxa")
    tbl_pr.append(tblW)
    for el in tbl_pr.findall(qn("w:tblCellSpacing")):
        tbl_pr.remove(el)


def _apply_widths(table, col_widths) -> None:
    """Stamp explicit tcW onto every physical <w:tc> element."""
    for row in table.rows:
        col_idx = 0
        for tc_el in row._tr.findall(qn("w:tc")):
            if col_idx >= len(col_widths):
                break
            tcPr = tc_el.get_or_add_tcPr()
            for el in tcPr.findall(qn("w:tcW")):
                tcPr.remove(el)
            span = 1
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None:
                span = int(gs.get(qn("w:val"), 1))
            w = sum(col_widths[col_idx:col_idx + span]) \
                if col_idx + span <= len(col_widths) \
                else sum(col_widths[col_idx:])
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)
            col_idx += span


def _style_all_cells(table, top_m=0, bot_m=0, left_m=72, right_m=72) -> None:
    for row in table.rows:
        for cell in row.cells:
            _cell_margins(cell, top_m, bot_m, left_m, right_m)


# ─────────────────────────── Row builders ───────────────────────────────────

def _full_row(table, text: str, height_pt: float, bold=False, size=10,
              bg: Optional[str] = None, border_all=False,
              color: Optional[RGBColor] = None, underline=False,
              exact=True) -> None:
    """Full-width (all 5 cols merged) row."""
    row = table.add_row()
    _set_row_height(row, height_pt, exact=exact)
    c = row.cells[0]
    c.merge(row.cells[4])          # 5 columns → merge 0 through 4
    _write(c, text, bold=bold, size=size, color=color, underline=underline)
    _cell_vAlign(c)
    _cell_margins(c, top=0, bottom=0, left=80, right=80)
    if bg:
        _cell_bg(c, bg)
    _cell_borders(c,
                  top=border_all, bottom=border_all,
                  left=border_all, right=border_all)


def _meta_row(table, lbl_l: str, val_l: str, lbl_r: str, val_r: str,
              height_pt: float = 11, fsize: float = 8.5) -> None:
    """Metadata row: [label | value×2 | label | value], no visible borders.

    Layout across 5 columns:
      col0 = left label  |  cols1-2 merged = left value
      col3 = right label |  col4 = right value
    """
    row = table.add_row()
    _set_row_height(row, height_pt, exact=True)
    cells = row.cells
    cells[1].merge(cells[2])       # left value spans 2 cols
    # col3 = right label (single), col4 = right value (single, last col)
    _write(cells[0], lbl_l, bold=True,  size=fsize, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _write(cells[1], val_l, bold=False, size=fsize, align=WD_ALIGN_PARAGRAPH.LEFT)
    _write(cells[3], lbl_r, bold=True,  size=fsize, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _write(cells[4], val_r, bold=False, size=fsize, align=WD_ALIGN_PARAGRAPH.LEFT)
    for c in [cells[0], cells[1], cells[3], cells[4]]:
        _cell_vAlign(c)
        _cell_margins(c, top=0, bottom=0, left=80, right=80)
        _cell_borders(c, top=False, bottom=False, left=False, right=False)


# ─────────────────────────── Main generator ─────────────────────────────────

def generate_exam_sheet(
    exam_type:     str,
    subject_name:  str,
    course_code:   str,
    semester_text: str,
    program:       str,
    batch:         str,
    students:      List[Dict],
    full_marks:    int,
    date_of_exam:  str,
    academic_year: str,
    output_name:   Optional[str] = None,
) -> str:
    """
    Build a single-page A4 print-ready exam marks sheet DOCX.
    Row heights auto-scale so up to ~71 students fit on one page.
    Returns the absolute path of the saved file.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if not output_name:
        tag  = exam_type.replace("-", "").replace(" ", "_")
        code = course_code.replace(" ", "_")
        btag = f"_{batch}" if batch else ""
        output_name = f"ExamSheet_{tag}_{code}{btag}.docx"

    out_path = os.path.join(OUTPUT_DIR, output_name)
    n = len(students)
    row_h, row_fs = _row_sizing(n)

    doc = Document()

    # Kill default Normal style spacing
    normal = doc.styles["Normal"]
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after  = Pt(0)

    # ── A4 portrait, tight margins ───────────────────────────────────────
    sec = doc.sections[0]
    sec.page_width       = Inches(8.27)
    sec.page_height      = Inches(11.69)
    sec.left_margin      = Inches(0.49)
    sec.right_margin     = Inches(0.49)
    sec.top_margin       = Inches(0.49)
    sec.bottom_margin    = Inches(0.49)
    sec.header_distance  = Inches(0.18)
    sec.footer_distance  = Inches(0.18)

    # "CONFIDENTIAL" page header
    hdr_para = sec.header.paragraphs[0]
    hdr_para.paragraph_format.space_before = Pt(0)
    hdr_para.paragraph_format.space_after  = Pt(0)
    hdr_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = hdr_para.add_run("CONFIDENTIAL – FOR OFFICIAL USE ONLY")
    hr.bold = True
    hr.font.name = "Times New Roman"
    hr.font.size = Pt(7)
    hr.font.color.rgb = _DKRED

    # Remove Word's default leading paragraph
    if doc.paragraphs:
        p = doc.paragraphs[0]._element
        p.getparent().remove(p)

    # ════════════════════════════════════════════════════════════════════
    # MAIN TABLE  (5 columns)
    # ════════════════════════════════════════════════════════════════════
    tbl = doc.add_table(rows=0, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tbl_setup(tbl, _COL_W)

    # ── Logo row: TU left (cols 0-2), Universal right (cols 3-4) ─────────
    r_logo = tbl.add_row()
    _set_row_height(r_logo, 52, exact=True)
    r_logo.cells[0].merge(r_logo.cells[2])
    r_logo.cells[3].merge(r_logo.cells[4])
    _add_image(r_logo.cells[0], _TU_LOGO,   height_inches=0.62,
               align=WD_ALIGN_PARAGRAPH.LEFT)
    _add_image(r_logo.cells[3], _UNIV_LOGO, height_inches=0.62,
               align=WD_ALIGN_PARAGRAPH.RIGHT)
    for c in [r_logo.cells[0], r_logo.cells[3]]:
        _cell_vAlign(c)
        _cell_margins(c, 0, 0, 60, 60)
        _cell_borders(c, top=False, bottom=False, left=False, right=False)

    # ── College name ─────────────────────────────────────────────────────
    _full_row(tbl, "Universal College, Maitidevi, Kathmandu",
              height_pt=18, bold=True, size=15, border_all=False)

    # ── Exam title ────────────────────────────────────────────────────────
    title = f"{exam_type.upper()} EXAMINATION MARKS – {academic_year}"
    _full_row(tbl, title, height_pt=20, bold=True, size=11,
              border_all=True, underline=True)

    # ── Metadata rows ────────────────────────────────────────────────────
    _meta_row(tbl,
              "Subject:",       f"{course_code} – {subject_name}",
              "Exam Type:",     exam_type,
              height_pt=14, fsize=10)
    _meta_row(tbl,
              "Semester:",      semester_text,
              "Academic Year:", academic_year,
              height_pt=14, fsize=10)
    _meta_row(tbl,
              "College:",       "Universal College",
              "Date of Exam:",  date_of_exam,
              height_pt=14, fsize=10)
    _meta_row(tbl,
              "Program:",       program,
              "Full Marks:",    str(full_marks),
              height_pt=14, fsize=10)

    # ── Column headers ────────────────────────────────────────────────────
    r_ch = tbl.add_row()
    _set_row_height(r_ch, 17, exact=True)
    col_headers = [
        (0, "S.No"),
        (1, "Student Name"),
        (2, "School/Student ID"),
        (3, "Obtained Marks"),
        (4, "Remarks"),
    ]
    for ci, label in col_headers:
        _write(r_ch.cells[ci], label, bold=True, size=9, color=_WHITE)
        _cell_bg(r_ch.cells[ci], _NAVY)
        _cell_vAlign(r_ch.cells[ci])
        _cell_margins(r_ch.cells[ci], 0, 0, 60, 60)
        _cell_borders(r_ch.cells[ci])

    # ── Student data rows ────────────────────────────────────────────────
    for i, stu in enumerate(students):
        r = tbl.add_row()
        _set_row_height(r, row_h, exact=True)
        alt = (i % 2 == 1)
        row_data = [
            (0, str(i + 1),                    WD_ALIGN_PARAGRAPH.CENTER),
            (1, stu.get("name", ""),            WD_ALIGN_PARAGRAPH.LEFT),
            (2, str(stu.get("student_id", "")), WD_ALIGN_PARAGRAPH.CENTER),
            (3, "",                             WD_ALIGN_PARAGRAPH.CENTER),
            (4, "",                             WD_ALIGN_PARAGRAPH.LEFT),
        ]
        for ci, text, align in row_data:
            _write(r.cells[ci], text, size=row_fs, align=align)
            _cell_vAlign(r.cells[ci])
            _cell_margins(r.cells[ci], 0, 0, 60, 60)
            _cell_borders(r.cells[ci])
            if alt:
                _cell_bg(r.cells[ci], _ALT)

    # ── Footer row ────────────────────────────────────────────────────────
    pass_mark = int(full_marks * 0.4) if full_marks > 0 else 0
    r_ft = tbl.add_row()
    _set_row_height(r_ft, 14, exact=True)
    r_ft.cells[0].merge(r_ft.cells[2])
    r_ft.cells[3].merge(r_ft.cells[4])
    _write(r_ft.cells[0], f"Total Students:  {n}", bold=True, size=9)
    _write(r_ft.cells[3], f"Pass Mark:  {pass_mark} (40%)", bold=True, size=9)
    for c in [r_ft.cells[0], r_ft.cells[3]]:
        _cell_vAlign(c)
        _cell_margins(c, 0, 0, 80, 80)
        _cell_borders(c)

    _apply_widths(tbl, _COL_W)
    _style_all_cells(tbl)

    # ════════════════════════════════════════════════════════════════════
    # SIGNATURE SECTION  (3 equal columns)
    # ════════════════════════════════════════════════════════════════════
    _spacer_para(doc, _SPACER_PT)

    SIG_W = _TOTAL_W // 3
    sig_tbl = doc.add_table(rows=0, cols=3)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _tbl_setup(sig_tbl, [SIG_W, SIG_W, SIG_W])

    r_sl = sig_tbl.add_row()
    _set_row_height(r_sl, 14, exact=True)
    sig_labels = [
        "Prepared By (Teacher's Signature & Name)",
        "Checked By (HOD Signature & Name)",
        "Approved By (Principal's Signature & Name)",
    ]
    for ci, text in enumerate(sig_labels):
        _write(r_sl.cells[ci], text, bold=True, size=9,
               align=WD_ALIGN_PARAGRAPH.LEFT)
        _cell_vAlign(r_sl.cells[ci])
        _cell_margins(r_sl.cells[ci], 0, 0, 80, 80)
        _cell_borders(r_sl.cells[ci])

    r_sc = sig_tbl.add_row()
    _set_row_height(r_sc, 46, exact=True)
    for ci in range(3):
        cell = r_sc.cells[ci]
        para = cell.paragraphs[0]
        para.clear()
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after  = Pt(0)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = para.add_run("\n\nDate: ________________________")
        run.font.name = "Times New Roman"
        run.font.size = Pt(9)
        _cell_margins(cell, 0, 0, 80, 80)
        _cell_borders(cell)

    _apply_widths(sig_tbl, [SIG_W, SIG_W, SIG_W])
    _style_all_cells(sig_tbl)

    doc.save(out_path)
    logger.info("Exam sheet saved (%d students, %.1fpt/row): %s",
                n, row_h, out_path)
    return out_path


def _spacer_para(doc, space_pt: float) -> None:
    """Exact-height spacer paragraph between tables."""
    p = doc.add_paragraph()
    run = p.add_run(" ")
    run.font.size = Pt(1)
    pPr = p._p.get_or_add_pPr()
    for el in pPr.findall(qn("w:spacing")):
        pPr.remove(el)
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"),   str(int(space_pt * 20)))
    sp.set(qn("w:after"),    "0")
    sp.set(qn("w:line"),     str(int(space_pt * 20)))
    sp.set(qn("w:lineRule"), "exact")
    pPr.append(sp)
