"""
config.py - Application configuration and constants
"""
import os
from datetime import date as _date


def current_bs_year() -> int:
    """Return the current Bikram Sambat (B.S.) year from the system date.

    Baisakh 1 (Nepali New Year) falls on approximately April 14 each year.
    Before that date: BS = Gregorian + 56.  On/after: BS = Gregorian + 57.
    """
    today = _date.today()
    offset = 57 if (today.month > 4 or (today.month == 4 and today.day >= 14)) else 56
    return today.year + offset


NEPALI_YEAR: int = current_bs_year()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_DIR    = os.path.join(BASE_DIR, "data")
EXCEL_DIR   = os.path.join(BASE_DIR, "excel")
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")
OUTPUT_DIR  = os.path.join(BASE_DIR, "output")

# Sub-folders — one per generation source
OUTPUT_STUDENTS_DIR  = os.path.join(OUTPUT_DIR, "students")
OUTPUT_MARKS_DIR     = os.path.join(OUTPUT_DIR, "marks")
OUTPUT_DOCUMENTS_DIR = os.path.join(OUTPUT_DIR, "documents")
OUTPUT_EXAM_DIR      = os.path.join(OUTPUT_DIR, "exam_sheets")

DB_PATH     = os.path.join(DATA_DIR, "student.db")

for _d in (DATA_DIR, EXCEL_DIR, TEMPLATE_DIR,
           OUTPUT_DIR, OUTPUT_STUDENTS_DIR, OUTPUT_MARKS_DIR,
           OUTPUT_DOCUMENTS_DIR, OUTPUT_EXAM_DIR):
    os.makedirs(_d, exist_ok=True)

APP_TITLE   = "Student Document Automation System"
APP_VERSION = "1.0.0"
WINDOW_SIZE = "1280x780"
MIN_SIZE    = (1100, 680)

# Colors (dark-blue/teal professional palette)
COLOR_BG        = "#1a1d2e"
COLOR_SIDEBAR   = "#151827"
COLOR_CARD      = "#1f2235"
COLOR_ACCENT    = "#4f8ef7"
COLOR_ACCENT2   = "#38c9a0"
COLOR_DANGER    = "#e05c6a"
COLOR_WARNING   = "#f5a623"
COLOR_TEXT      = "#e8eaf6"
COLOR_SUBTEXT   = "#8b92b5"
COLOR_BORDER    = "#2c3050"
COLOR_HOVER     = "#2a2f4a"
COLOR_ROW_ODD   = "#1f2235"
COLOR_ROW_EVEN  = "#1a1d2e"
COLOR_ROW_SEL   = "#2a3a6a"
COLOR_ENTRY_BG  = "#12152a"

FONT_HEADING = ("Segoe UI", 18, "bold")
FONT_SUBHEAD = ("Segoe UI", 13, "bold")
FONT_BODY    = ("Segoe UI", 11)
FONT_SMALL   = ("Segoe UI", 9)
FONT_MONO    = ("Consolas", 10)

STUDENT_FIELDS = [
    "student_id", "name", "faculty", "program", "semester",
    "batch", "address", "phone", "email", "dob",
]

FIELD_LABELS = {
    "student_id": "Student ID",
    "name":       "Full Name",
    "faculty":    "Faculty",
    "program":    "Program",
    "semester":   "Semester",
    "batch":      "Batch",
    "address":    "Address",
    "phone":      "Phone",
    "email":      "Email",
    "dob":        "Date of Birth",
}
