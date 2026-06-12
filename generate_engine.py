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
from docx.enum.section import WD_ORIENTATION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import database as db
import marks_engine as me
from config import BASE_DIR, TEMPLATE_DIR, OUTPUT_DOCUMENTS_DIR as OUTPUT_DIR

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


def _sem_short_text(semester: str) -> str:
    """Short semester label: '1st Semester', '2nd Semester', etc."""
    try:
        n = int(semester)
        return f"{me._ORDINALS.get(n, str(n))} Semester"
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


def _fill_subject_semester(doc: Document, subject: str, semester: str,
                            font_pt: Optional[float] = None,
                            bold_labels: bool = False) -> None:
    """Fill Subject/Semester paragraph using a right-aligned tab stop.

    font_pt:     override font size for all runs (None = keep template size).
    bold_labels: make 'Subject:' and 'Semester:' bold; values stay normal.
    """
    for para in doc.paragraphs:
        if "Subject:" in para.text and "Semester" in para.text:
            saved_rPr = None
            if para.runs:
                rPr_el = para.runs[0]._r.find(qn("w:rPr"))
                saved_rPr = copy.deepcopy(rPr_el) if rPr_el is not None else None

            for run in list(para.runs):
                para._p.remove(run._r)

            def _make_rPr(bold: bool = False) -> Optional[OxmlElement]:
                rPr = OxmlElement("w:rPr")
                # Carry over non-bold/non-size props from template
                if saved_rPr is not None:
                    for child in saved_rPr:
                        local = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                        if local not in ("b", "bCs", "sz", "szCs"):
                            rPr.append(copy.deepcopy(child))
                if bold:
                    rPr.append(OxmlElement("w:b"))
                    rPr.append(OxmlElement("w:bCs"))
                if font_pt is not None:
                    val = str(int(font_pt * 2))   # half-points
                    sz = OxmlElement("w:sz");  sz.set(qn("w:val"), val)
                    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), val)
                    rPr.append(sz); rPr.append(szCs)
                return rPr if len(rPr) else None

            def _run(text: str, bold: bool = False) -> OxmlElement:
                r = OxmlElement("w:r")
                rPr = _make_rPr(bold)
                if rPr is not None:
                    r.append(rPr)
                t = OxmlElement("w:t")
                t.text = text
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                r.append(t)
                return r

            def _tab_run() -> OxmlElement:
                r = OxmlElement("w:r")
                rPr = _make_rPr(False)
                if rPr is not None:
                    r.append(rPr)
                r.append(OxmlElement("w:tab"))
                return r

            para._p.append(_run("Subject: ", bold=bold_labels))
            para._p.append(_run(subject))
            para._p.append(_tab_run())
            para._p.append(_run("Semester: ", bold=bold_labels))
            para._p.append(_run(semester))

            # Right-aligned tab stop at text-area right edge
            sec = doc.sections[0]
            text_w_twips = int(
                (sec.page_width - sec.left_margin - sec.right_margin) / 635
            )
            pPr = para._p.get_or_add_pPr()
            for old in pPr.findall(qn("w:tabs")):
                pPr.remove(old)
            tabs_el = OxmlElement("w:tabs")
            tab_el  = OxmlElement("w:tab")
            tab_el.set(qn("w:val"), "right")
            tab_el.set(qn("w:pos"), str(text_w_twips))
            tabs_el.append(tab_el)
            pPr.append(tabs_el)
            return


# ──────────────────────────── Print layout helpers ──────────────────────────

def _set_portrait_narrow(doc: Document,
                         top_cm: float = 3.5, bottom_cm: float = 1.5,
                         left_cm: float = 1.5, right_cm: float = 1.5) -> None:
    """Portrait A4 with margins suited for a logo header.

    top_cm=3.5 leaves ~2.7 cm of header area (3.5 - 0.8 header_distance)
    for a logo row (~1.5 cm) plus a bottom-border separator.
    """
    sec = doc.sections[0]
    if sec.page_width > sec.page_height:
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
    sec.orientation   = WD_ORIENTATION.PORTRAIT
    sec.top_margin    = Cm(top_cm)
    sec.bottom_margin = Cm(bottom_cm)
    sec.left_margin   = Cm(left_cm)
    sec.right_margin  = Cm(right_cm)
    # Push header closer to the top edge so the logo doesn't crowd body text
    pgMar = sec._sectPr.find(qn("w:pgMar"))
    if pgMar is not None:
        pgMar.set(qn("w:header"), str(int(Cm(0.8) / 635)))


def _remove_table_borders(table) -> None:
    """Make all table borders invisible."""
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "none")
        b.set(qn("w:sz"), "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        tblBorders.append(b)
    tblPr.append(tblBorders)


def _rebuild_assignment_header(doc: Document) -> None:
    """Relocate the template's own logo images into a proper 3-column layout.

    The template's header already contains two inline logo runs (TU first,
    UC second) inside Para[0].  This function:
      1. Extracts those two logo runs — no new images are added.
      2. Moves the TU run to a left column and the UC run to a right column.
      3. Places the remaining text paragraphs (college name, address, etc.)
         in the centre column, preserving all original fonts/sizes/bold.
      4. Fixes alignment (CENTER) and strips space-padding runs.
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    hdr    = doc.sections[0].header
    hdr_el = hdr._element

    # ── Step 1: save all existing header paragraphs ───────────────────────────
    saved_p_elems = list(hdr_el.findall(qn("w:p")))

    # ── Step 2: pull logo runs out of Para[0] ─────────────────────────────────
    # Para[0] structure: run(TU drawing), run(UC drawing), run(spaces), run(text)
    tu_run = uc_run = None
    if saved_p_elems:
        logo_runs = []
        for r in list(saved_p_elems[0].findall(qn("w:r"))):
            if r.find(qn("w:drawing")) is not None:
                logo_runs.append(r)
                saved_p_elems[0].remove(r)   # detach from paragraph
        if len(logo_runs) >= 1:
            tu_run = logo_runs[0]
        if len(logo_runs) >= 2:
            uc_run = logo_runs[1]

    # ── Step 3: clear header, build borderless 3-column table ─────────────────
    for child in list(hdr_el):
        hdr_el.remove(child)

    sec        = doc.sections[0]
    text_w     = sec.page_width - sec.left_margin - sec.right_margin   # EMUs
    logo_col_w = Cm(3.2)           # wide enough for TU logo (~2.88 cm)
    mid_w      = text_w - 2 * logo_col_w

    tbl = hdr.add_table(rows=1, cols=3, width=text_w)
    _remove_table_borders(tbl)

    def _set_cell_w(cell, emu: int) -> None:
        tcPr = cell._tc.get_or_add_tcPr()
        tcW  = tcPr.find(qn("w:tcW"))
        if tcW is None:
            tcW = OxmlElement("w:tcW")
            tcPr.append(tcW)
        tcW.set(qn("w:w"),    str(int(emu / 635)))
        tcW.set(qn("w:type"), "dxa")

    _set_cell_w(tbl.cell(0, 0), logo_col_w)
    _set_cell_w(tbl.cell(0, 1), mid_w)
    _set_cell_w(tbl.cell(0, 2), logo_col_w)

    for cell in tbl.row_cells(0):
        tcPr   = cell._tc.get_or_add_tcPr()
        vAlign = OxmlElement("w:vAlign")
        vAlign.set(qn("w:val"), "center")
        tcPr.append(vAlign)

    # ── Step 4: UC logo run → left cell ──────────────────────────────────────
    left_p = tbl.cell(0, 0).paragraphs[0]
    left_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if uc_run is not None:
        left_p._p.append(uc_run)

    # ── Step 5: text paragraphs → middle cell (all fonts/sizes kept as-is) ───
    mid_tc = tbl.cell(0, 1)._tc
    for p in mid_tc.findall(qn("w:p")):   # remove auto-created empty para
        mid_tc.remove(p)

    for p_el in saved_p_elems:
        # Ensure CENTER alignment; preserve if already set
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
        if pPr.find(qn("w:jc")) is None:
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            pPr.append(jc)
        # Remove space-only runs (were used for manual centering in template)
        for r in list(p_el.findall(qn("w:r"))):
            t_els = r.findall(qn("w:t"))
            if t_els and all((t.text or "").strip() == "" for t in t_els):
                p_el.remove(r)
        mid_tc.append(p_el)

    # ── Step 6: TU logo run → right cell ─────────────────────────────────────
    right_p = tbl.cell(0, 2).paragraphs[0]
    right_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if tu_run is not None:
        right_p._p.append(tu_run)

    # ── Step 7: thin separator line beneath header ────────────────────────────
    sep  = hdr.add_paragraph()
    pPr  = sep._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    btm  = OxmlElement("w:bottom")
    btm.set(qn("w:val"),   "single")
    btm.set(qn("w:sz"),    "6")
    btm.set(qn("w:space"), "1")
    btm.set(qn("w:color"), "000000")
    pBdr.append(btm)
    pPr.append(pBdr)


def _calc_row_height(section, n_rows: int,
                     pre_table_cm: float = 2.5) -> float:
    """Compute per-row height (cm) so n_rows fit within one body page.

    pre_table_cm: estimated height of paragraphs above the table
                  (title + subject line + blank lines).
    """
    usable_cm  = (section.page_height - section.top_margin - section.bottom_margin) / 360000
    available  = usable_cm - pre_table_cm
    row_ht     = available / n_rows
    return max(0.45, min(0.75, row_ht))


def _compact_table(table, row_ht_cm: float = 0.5, font_pt: float = 9.5,
                   header_rows: int = 1) -> None:
    """Lock all rows to an exact fixed height and reduce font for single-page fit.

    header_rows: first N rows get row_ht_cm + 0.1 cm to stay slightly taller.
    """
    for r_idx, row in enumerate(table.rows):
        ht = Cm(row_ht_cm + 0.1 if r_idx < header_rows else row_ht_cm)
        tr = row._tr
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        trH = trPr.find(qn("w:trHeight"))
        if trH is None:
            trH = OxmlElement("w:trHeight")
            trPr.append(trH)
        trH.set(qn("w:val"), str(int(ht / 635)))   # EMU → twips
        trH.set(qn("w:hRule"), "exact")
        for cell in _unique_cells(row):
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(font_pt)


def _set_table_full_width(table) -> None:
    """Force table to span 100 % of the text area (overrides any fixed widths)."""
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), "5000")    # 5000 fiftieths-of-a-percent = 100 %
    tblW.set(qn("w:type"), "pct")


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
    """Pre-fill Assignment_template.docx with student names.

    Layout: portrait A4, logo header, dynamic row height so the exact number
    of students (not a fixed 34) fills one page.
    """
    students = db.filter_students(batch=batch) if batch else db.filter_students(semester=semester)
    doc = _open_template("Assignment_template.docx")

    # Page layout first — header and tab-stop calculations depend on dimensions
    _set_portrait_narrow(doc)
    _rebuild_assignment_header(doc)
    _fill_subject_semester(doc, subject_name, _sem_text(semester),
                           font_pt=11, bold_labels=True)

    table = doc.tables[0]
    _set_table_full_width(table)

    HEADER = 1
    _ensure_data_rows(table, HEADER, len(students), template_row_idx=HEADER)

    for i, stu in enumerate(students):
        cells = _unique_cells(table.rows[HEADER + i])
        if len(cells) >= 2:
            _set_cell_text(cells[0], str(i + 1))
            _set_cell_text(cells[1], stu["name"])

    # Row height sized to fit exactly these students on one page
    row_ht = _calc_row_height(doc.sections[0], n_rows=len(table.rows))
    _compact_table(table, row_ht_cm=row_ht, font_pt=9.5, header_rows=HEADER)

    return _save_doc(doc, _safe_name("Assignment", subject_name[:25], semester, batch))


# ──────────────────────────── 2. Cover Page ───────────────────────────────

def _fill_coverpage_textbox(p_el, faculty: str, subject: str, class_time: str) -> None:
    """Fill and bold the Name of Faculty / Subject / Class time lines in the
    floating textbox that lives inside P15 of the cover page template."""
    txbx_content = p_el.find('.//' + qn("w:txbxContent"))
    if txbx_content is None:
        return

    field_map = {
        "name of faculty:": faculty,
        "subject:": subject,
        "class time:": class_time,
    }

    for w_p in txbx_content.findall(qn("w:p")):
        para_text = "".join(
            (t.text or "") for t in w_p.findall('.//' + qn("w:t"))
        ).strip().lower()

        matched_value = next(
            (v for k, v in field_map.items() if k in para_text), None
        )
        if matched_value is None:
            continue

        # Make every existing run's label text bold
        for w_r in w_p.findall(qn("w:r")):
            rPr = w_r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                w_r.insert(0, rPr)
            if rPr.find(qn("w:b")) is None:
                rPr.insert(0, OxmlElement("w:b"))
            if rPr.find(qn("w:bCs")) is None:
                rPr.insert(1, OxmlElement("w:bCs"))

        if matched_value:
            # Inherit font/size from first run's rPr, but without bold
            first_r = w_p.find(qn("w:r"))
            val_rPr = None
            if first_r is not None:
                src_rPr = first_r.find(qn("w:rPr"))
                if src_rPr is not None:
                    val_rPr = copy.deepcopy(src_rPr)
                    for tag in ("w:b", "w:bCs"):
                        el = val_rPr.find(qn(tag))
                        if el is not None:
                            val_rPr.remove(el)

            val_r = OxmlElement("w:r")
            if val_rPr is not None:
                val_r.append(val_rPr)
            t_el = OxmlElement("w:t")
            t_el.text = matched_value
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            val_r.append(t_el)
            w_p.append(val_r)


def generate_coverpage(title: str, year: str, semester: str = "",
                       faculty: str = "", subject: str = "",
                       class_time: str = "") -> str:
    """Fill Coverpage_template.docx with title, year, semester, and optional
    faculty / subject / class time values inside the decorative textbox."""
    doc = _open_template("Coverpage_template.docx")

    for para in doc.paragraphs:
        pt = para.text.strip()
        if "Register" in pt and any(c.isdigit() for c in pt):
            _set_para_text(para, f"{title}, {year}")
            break

    for para in doc.paragraphs:
        if para.text.strip().startswith("Semester:"):
            # Update the semester text run in-place (preserves drawing run)
            if semester:
                sem_label = _sem_short_text(semester)
                for child in para._p:
                    if child.tag == qn("w:r"):
                        t_el = child.find(qn("w:t"))
                        if t_el is not None:
                            t_el.text = f"Semester: {sem_label}"
                            t_el.set(
                                "{http://www.w3.org/XML/1998/namespace}space",
                                "preserve",
                            )
                            break
            # Fill the floating textbox with faculty / subject / class time
            _fill_coverpage_textbox(para._p, faculty, subject, class_time)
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
            _set_cell_text(cells[3], str(stu["total"]) if stu.get("has_marks") else "")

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
    midterm_fm: str,
    midterm_pm: str,
    preboard_fm: str,
    preboard_pm: str,
) -> str:
    """Fill Marks Ledger with students and FM/PM for Mid-Term and Pre-Board columns."""
    students = db.get_marks_for_subject(course_code, semester=semester, batch=batch)
    doc = _open_template("Marks Ledger_template.docx")
    _set_portrait_narrow(doc)
    _fill_subject_semester(doc, subject_name, _sem_text(semester),
                           font_pt=11, bold_labels=True)

    table = doc.tables[0]
    # Template: R00 group header, R01 column label header, R02+ blank data rows
    HEADER = 2
    _ensure_data_rows(table, HEADER, len(students), template_row_idx=HEADER)
    _set_table_full_width(table)

    for i, stu in enumerate(students):
        cells = _unique_cells(table.rows[HEADER + i])
        # columns: [S.No, Name, MT-FM, MT-PM, MT-OM, PB-FM, PB-PM, PB-OM, Remarks]
        if len(cells) >= 9:
            _set_cell_text(cells[0], str(i + 1))
            _set_cell_text(cells[1], stu["name"])
            _set_cell_text(cells[2], midterm_fm)
            _set_cell_text(cells[3], midterm_pm)
            _set_cell_text(cells[5], preboard_fm)
            _set_cell_text(cells[6], preboard_pm)

    row_ht = _calc_row_height(doc.sections[0], n_rows=len(table.rows), pre_table_cm=3.0)
    _compact_table(table, row_ht_cm=row_ht, font_pt=9.5, header_rows=HEADER)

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
