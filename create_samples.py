"""
create_samples.py - Generates sample Excel and DOCX template files
Run once: python create_samples.py
"""
import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_DIR    = os.path.join(BASE_DIR, "excel")
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")
os.makedirs(EXCEL_DIR, exist_ok=True)
os.makedirs(TEMPLATE_DIR, exist_ok=True)


def create_sample_excel():
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Students"

    headers = ["student_id","name","faculty","program","semester",
               "batch","address","phone","email","dob"]

    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h.replace("_", " ").title())
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 22

    students = [
        ("STU001","Aarav Sharma","Faculty of Engineering","Computer Science","6","2019","Kathmandu, Nepal","9841123456","aarav.sharma@example.com","2001-03-15"),
        ("STU002","Priya Thapa","Faculty of Engineering","Information Technology","4","2020","Pokhara, Nepal","9842234567","priya.thapa@example.com","2002-07-22"),
        ("STU003","Rohan Gupta","Faculty of Management","Business Administration","2","2021","Lalitpur, Nepal","9843345678","rohan.gupta@example.com","2003-01-09"),
        ("STU004","Sita Rai","Faculty of Science","Physics","8","2018","Biratnagar, Nepal","9844456789","sita.rai@example.com","2000-11-28"),
        ("STU005","Bikash Magar","Faculty of Engineering","Electronics","6","2019","Butwal, Nepal","9845567890","bikash.magar@example.com","2001-05-04"),
        ("STU006","Anita Karki","Faculty of Management","Finance","4","2020","Dhangadhi, Nepal","9846678901","anita.karki@example.com","2002-09-17"),
        ("STU007","Sumit Lama","Faculty of Science","Chemistry","2","2021","Hetauda, Nepal","9847789012","sumit.lama@example.com","2003-12-30"),
        ("STU008","Nisha Tamang","Faculty of Engineering","Civil Engineering","6","2019","Janakpur, Nepal","9848890123","nisha.tamang@example.com","2001-08-11"),
        ("STU009","Arjun Basnet","Faculty of Law","LLB","4","2020","Birgunj, Nepal","9849901234","arjun.basnet@example.com","2002-02-14"),
        ("STU010","Meena Shrestha","Faculty of Engineering","Computer Science","2","2021","Bhaktapur, Nepal","9840012345","meena.shrestha@example.com","2003-06-25"),
    ]

    alt_fill = PatternFill("solid", fgColor="EEF2FF")
    for row_idx, row_data in enumerate(students, 2):
        for col, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if row_idx % 2 == 0:
                cell.fill = alt_fill

    col_widths = [12,22,26,24,10,8,22,14,30,12]
    for col, w in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1,column=col).column_letter].width = w

    path = os.path.join(EXCEL_DIR, "students.xlsx")
    wb.save(path)
    print(f"  Created: {path}")


def create_sample_templates():
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import copy

    def set_cell_bg(cell, hex_color):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), hex_color)
        tcPr.append(shd)

    # ── Template 1: Enrollment Certificate ──
    doc = Document()
    sections = doc.sections
    sec = sections[0]
    sec.top_margin    = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin   = Cm(3)
    sec.right_margin  = Cm(3)

    for style_name in ("Normal", "Heading 1"):
        style = doc.styles[style_name]
        style.font.name = "Calibri"

    # Header
    hdr_p = doc.add_paragraph()
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = hdr_p.add_run("TRITON UNIVERSITY")
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1a, 0x3c, 0x7a)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = sub_p.add_run("Office of the Registrar — Student Affairs Division")
    run2.font.size = Pt(11)
    run2.font.color.rgb = RGBColor(0x55, 0x66, 0x88)

    doc.add_paragraph()

    cert_p = doc.add_paragraph()
    cert_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cert_run = cert_p.add_run("ENROLLMENT CERTIFICATE")
    cert_run.font.size = Pt(15)
    cert_run.font.bold = True
    cert_run.font.color.rgb = RGBColor(0x1a, 0x3c, 0x7a)

    doc.add_paragraph()

    body_p = doc.add_paragraph()
    body_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body_p.add_run(
        "This is to certify that the following student is currently enrolled at "
        "Triton University and is a bonafide student of this institution:"
    )

    doc.add_paragraph()

    # Info table
    tbl = doc.add_table(rows=10, cols=2)
    tbl.style = "Table Grid"
    info = [
        ("Student ID",     "{{student_id}}"),
        ("Full Name",      "{{name}}"),
        ("Faculty",        "{{faculty}}"),
        ("Program",        "{{program}}"),
        ("Semester",       "{{semester}}"),
        ("Batch",          "{{batch}}"),
        ("Date of Birth",  "{{dob}}"),
        ("Phone",          "{{phone}}"),
        ("Email",          "{{email}}"),
        ("Address",        "{{address}}"),
    ]
    for i, (label, value) in enumerate(info):
        label_cell = tbl.cell(i, 0)
        value_cell = tbl.cell(i, 1)
        label_cell.text = label
        value_cell.text = value
        label_cell.paragraphs[0].runs[0].bold = True
        label_cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0x1a, 0x3c, 0x7a)
        set_cell_bg(label_cell, "EEF3FF")

    for col in tbl.columns:
        for cell in col.cells:
            cell.paragraphs[0].runs[0].font.size = Pt(10) if cell.paragraphs[0].runs else None

    doc.add_paragraph()
    doc.add_paragraph()

    sign_p = doc.add_paragraph()
    sign_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sign_p.add_run("_______________________________\n").bold = True
    sign_p.add_run("Registrar\nTriton University")

    doc.add_paragraph()
    note_p = doc.add_paragraph()
    note_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note_r = note_p.add_run("This document is system-generated. For verification, contact the Registrar's Office.")
    note_r.font.size = Pt(8)
    note_r.font.color.rgb = RGBColor(0xaa, 0xaa, 0xaa)

    path1 = os.path.join(TEMPLATE_DIR, "Enrollment_Certificate.docx")
    doc.save(path1)
    print(f"  Created: {path1}")

    # ── Template 2: Bonafide Letter ──
    doc2 = Document()
    sec2 = doc2.sections[0]
    sec2.top_margin = sec2.bottom_margin = Cm(2.5)
    sec2.left_margin = sec2.right_margin = Cm(3)

    h = doc2.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = h.add_run("TRITON UNIVERSITY")
    hr.bold = True; hr.font.size = Pt(20)
    hr.font.color.rgb = RGBColor(0x1a, 0x3c, 0x7a)

    doc2.add_paragraph().add_run("Date: __________________").italic = True
    doc2.add_paragraph()

    sub = doc2.add_paragraph()
    sub.add_run("Subject: ").bold = True
    sub.add_run("Bonafide Student Certificate — {{name}}")

    doc2.add_paragraph()
    body = doc2.add_paragraph()
    body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body.add_run(
        "To Whom It May Concern,\n\n"
        "This letter certifies that {{name}} (Student ID: {{student_id}}) is a bonafide student "
        "of Triton University, currently enrolled in the {{program}} program under {{faculty}}. "
        "The student is in Semester {{semester}} of the {{batch}} batch.\n\n"
        "The student's contact details are as follows: Phone — {{phone}}, "
        "Email — {{email}}, Address — {{address}}.\n\n"
        "This certificate is issued upon the student's request for official purposes."
    )

    doc2.add_paragraph()
    doc2.add_paragraph()
    sp = doc2.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sp.add_run("_______________________________\n").bold = True
    sp.add_run("Dean of Students\nTriton University")

    path2 = os.path.join(TEMPLATE_DIR, "Bonafide_Letter.docx")
    doc2.save(path2)
    print(f"  Created: {path2}")

    # ── Template 3: Transcript Request Letter ──
    doc3 = Document()
    sec3 = doc3.sections[0]
    sec3.top_margin = sec3.bottom_margin = Cm(2.5)
    sec3.left_margin = sec3.right_margin = Cm(3)

    h3 = doc3.add_paragraph()
    h3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h3r = h3.add_run("TRITON UNIVERSITY")
    h3r.bold = True; h3r.font.size = Pt(20)
    h3r.font.color.rgb = RGBColor(0x1a, 0x3c, 0x7a)

    doc3.add_paragraph()
    t3 = doc3.add_paragraph()
    t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t3r = t3.add_run("TRANSCRIPT REQUEST FORM")
    t3r.bold = True; t3r.font.size = Pt(14)

    doc3.add_paragraph()
    detail_tbl = doc3.add_table(rows=6, cols=2)
    detail_tbl.style = "Table Grid"
    for i, (lbl, val) in enumerate([
        ("Student Name", "{{name}}"),
        ("Student ID",   "{{student_id}}"),
        ("Program",      "{{program}}"),
        ("Faculty",      "{{faculty}}"),
        ("Batch",        "{{batch}}"),
        ("Semester",     "{{semester}}"),
    ]):
        detail_tbl.cell(i, 0).text = lbl
        detail_tbl.cell(i, 1).text = val
        detail_tbl.cell(i, 0).paragraphs[0].runs[0].bold = True

    doc3.add_paragraph()
    doc3.add_paragraph(
        "I, {{name}}, hereby request an official transcript of my academic records. "
        "The transcript should be sent to the address below:\n\n{{address}}"
    ).alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc3.add_paragraph()
    sp3 = doc3.add_paragraph()
    sp3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sp3.add_run("_______________________________\n").bold = True
    sp3.add_run("Student Signature\n{{name}}")

    path3 = os.path.join(TEMPLATE_DIR, "Transcript_Request.docx")
    doc3.save(path3)
    print(f"  Created: {path3}")


if __name__ == "__main__":
    print("Creating sample files…")
    create_sample_excel()
    create_sample_templates()
    print("Done.")
