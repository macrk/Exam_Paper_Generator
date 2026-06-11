"""
excel_import.py - Excel (.xlsx) to SQLite import logic
"""
import re
import logging
import pandas as pd
from typing import Tuple, Dict, Any, List
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from config import STUDENT_FIELDS, FIELD_LABELS
import database as db
from utils import clean_phone

logger = logging.getLogger(__name__)

# All keys must be slug-normalised (lowercase, only [a-z0-9_]).
COLUMN_ALIASES = {
    # ── student_id ──────────────────────────────────────────────────────────
    "id":                        "student_id",
    "studentid":                 "student_id",
    "student_id":                "student_id",
    "rollno":                    "student_id",
    "roll_no":                   "student_id",
    "rollnumber":                "student_id",
    "roll_number":               "student_id",
    "regno":                     "student_id",
    "reg_no":                    "student_id",
    "regnumber":                 "student_id",
    "reg_number":                "student_id",
    "registrationno":            "student_id",
    "registration_no":           "student_id",
    "enrollmentno":              "student_id",
    "enrollment_no":             "student_id",
    "admissionno":               "student_id",
    "admission_no":              "student_id",
    "school_student_id":         "student_id",
    "university_regis_no":       "student_id",
    "university_exam_symbol_no": "student_id",
    # ── name ────────────────────────────────────────────────────────────────
    "name":                      "name",
    "fullname":                  "name",
    "full_name":                 "name",
    "studentname":               "name",
    "student_name":              "name",
    "studentfullname":           "name",
    "student_full_name":         "name",
    # ── faculty ─────────────────────────────────────────────────────────────
    "faculty":                   "faculty",
    "school":                    "faculty",
    "college":                   "faculty",
    "department":                "faculty",
    "dept":                      "faculty",
    # ── program ─────────────────────────────────────────────────────────────
    "program":                   "program",
    "programme":                 "program",
    "course":                    "program",
    "degree":                    "program",
    "major":                     "program",
    "stream":                    "program",
    # ── program_semester (virtual — parsed into program/semester/batch) ─────
    "program_semester":          "program_semester",
    # ── semester ────────────────────────────────────────────────────────────
    "semester":                  "semester",
    "sem":                       "semester",
    "semno":                     "semester",
    "sem_no":                    "semester",
    "semnum":                    "semester",
    "year_of_study":             "semester",
    "levelofstudies":            "semester",
    # ── batch ───────────────────────────────────────────────────────────────
    "batch":                     "batch",
    "year":                      "batch",
    "section":                   "batch",
    "intake":                    "batch",
    "admissionyear":             "batch",
    "admission_year":            "batch",
    "joinedyear":                "batch",
    "joined_year":               "batch",
    # ── address ─────────────────────────────────────────────────────────────
    "address":                   "address",
    "address_1":                 "address",
    "permanentaddress":          "address",
    "permanent_address":         "address",
    "homeaddress":               "address",
    "home_address":              "address",
    # ── phone ───────────────────────────────────────────────────────────────
    "phone":                     "phone",
    "phoneno":                   "phone",
    "phone_no":                  "phone",
    "phonenumber":               "phone",
    "phone_number":              "phone",
    "mobile":                    "phone",
    "mobileno":                  "phone",
    "mobile_no":                 "phone",
    "mobilenumber":              "phone",
    "mobile_number":             "phone",
    "contact":                   "phone",
    "contactno":                 "phone",
    "contact_no":                "phone",
    "contactnumber":             "phone",
    "tel":                       "phone",
    "telephone":                 "phone",
    # ── email ───────────────────────────────────────────────────────────────
    "email":                     "email",
    "emailaddress":              "email",
    "email_address":             "email",
    "mail":                      "email",
    # ── dob ─────────────────────────────────────────────────────────────────
    "dob":                       "dob",
    "dateofbirth":               "dob",
    "date_of_birth":             "dob",
    "birthdate":                 "dob",
    "birth_date":                "dob",
    "birthday":                  "dob",
    "born":                      "dob",
    "d_o_b":                     "dob",
    "dobdate":                   "dob",
}

# Columns that appear in Excel for display/numbering only — ignored, no warning.
_IGNORE_COLS = {
    "sn", "s_no", "sr", "srno", "serialno", "serial_no",
    "slno", "sl_no", "no",
    "program_semester",   # virtual — expanded into program/semester/batch
    "address_2",          # secondary address line — ignored after address_1 is mapped
}


def _slug(text: str) -> str:
    """Lowercase; replace every run of non-alphanumeric chars with a single _."""
    return re.sub(r"[^a-z0-9]+", "_", text.strip().lower()).strip("_")


def _normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    slugged = [_slug(c) for c in df.columns]
    rename_map = {slug: COLUMN_ALIASES[slug] for slug in slugged if slug in COLUMN_ALIASES}
    df.columns = slugged
    return df.rename(columns=rename_map)


def _deduplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    """When multiple columns share the same name after renaming, coalesce them
    (first non-NaN, non-empty value wins per row) then drop the duplicates."""
    counts: dict = {}
    for col in df.columns:
        counts[col] = counts.get(col, 0) + 1

    dupes = [col for col, count in counts.items() if count > 1]
    if not dupes:
        return df

    for col in dupes:
        dup_df = df.loc[:, df.columns == col]

        def _first_valid(row):
            for v in row:
                if pd.notna(v) and str(v).strip():
                    return str(v).strip()
            return ""

        coalesced = dup_df.apply(_first_valid, axis=1)
        df = df.loc[:, df.columns != col].copy()
        df.insert(0, col, coalesced)
        logger.info("Merged %d duplicate '%s' columns into one.", len(dup_df.columns), col)

    return df


def _parse_program_semester(value: str) -> Dict[str, str]:
    """Parse a combined cell like 'BCA 2nd Sem 2019' into program/semester/batch."""
    value = str(value).strip()
    if not value:
        return {"program": "", "semester": "", "batch": ""}

    tokens = [tok for tok in re.split(r"\s+", value) if tok]
    program = semester = batch = ""

    if len(tokens) >= 4 and tokens[-1].isdigit() and tokens[-2].lower() == "sem":
        program  = " ".join(tokens[:-3])
        semester = " ".join(tokens[-3:-1])
        batch    = tokens[-1]
    elif len(tokens) >= 3 and tokens[-1].isdigit():
        program  = " ".join(tokens[:-2])
        semester = tokens[-2]
        batch    = tokens[-1]
    elif len(tokens) >= 2:
        program  = tokens[0]
        semester = " ".join(tokens[1:])
    else:
        program = tokens[0]

    return {"program": program, "semester": semester, "batch": batch}


def _prepare_records(df: pd.DataFrame) -> pd.DataFrame:
    """Expand program_semester virtual column into program, semester, batch."""
    if "program_semester" not in df.columns:
        return df

    parsed = df["program_semester"].fillna("").astype(str).apply(_parse_program_semester)
    for field in ("program", "semester", "batch"):
        if field not in df.columns:
            df[field] = ""

    for idx, values in parsed.items():
        for field in ("program", "semester", "batch"):
            current = str(df.at[idx, field]).strip()
            parsed_val = values[field]
            # For batch: prefer a 4-digit year from program_semester over a
            # section letter (e.g. "A") that came from a "Section" column.
            if field == "batch" and parsed_val.isdigit() and not current.isdigit():
                df.at[idx, field] = parsed_val
            elif not current:
                df.at[idx, field] = parsed_val

    if "phone" in df.columns:
        df["phone"] = df["phone"].apply(lambda v: clean_phone(str(v)))

    return df


def _warn_unknown_columns(df: pd.DataFrame) -> None:
    known = set(STUDENT_FIELDS) | _IGNORE_COLS
    unknown = [c for c in df.columns if c not in known]
    if unknown:
        logger.warning(
            "Excel columns not mapped to any DB field (ignored): %s",
            ", ".join(unknown),
        )


def _read_excel_df(path: str) -> pd.DataFrame:
    """Read an Excel or HTML-masquerading-as-xls file into a DataFrame."""
    p = str(path).lower()
    if p.endswith(".xls"):
        # Try real xls first; fall back to HTML (Microsoft's HTML-as-xls export).
        try:
            return pd.read_excel(path, dtype=str, engine="xlrd")
        except Exception:
            tables = pd.read_html(path)
            if not tables:
                raise ValueError("No tables found in HTML-format .xls file.")
            return tables[0].astype(str).replace("nan", "")
    return pd.read_excel(path, dtype=str)


def import_excel(path: str) -> Tuple[bool, str, Dict[str, Any]]:
    try:
        df = _read_excel_df(path)
    except Exception as exc:
        return False, f"Cannot read Excel file: {exc}", {}

    if df.empty:
        return False, "Excel file contains no data.", {}

    df = _normalise_columns(df)
    df = _deduplicate_columns(df)
    df = df.fillna("")
    df = _prepare_records(df)
    _warn_unknown_columns(df)

    if "student_id" not in df.columns or df["student_id"].str.strip().eq("").all():
        return False, (
            "Excel file must contain a Student ID column. "
            "Accepted names (case-insensitive, punctuation ignored): "
            "School Student ID, University Regis. No, University Exam Symbol No., "
            "id, student_id, Roll No., Reg. No., Enrollment No."
        ), {}

    records = df.to_dict(orient="records")
    stats = db.upsert_students(records)

    msg = (
        f"Import complete — "
        f"{stats['inserted']} inserted, "
        f"{stats['updated']} updated, "
        f"{stats['skipped']} skipped."
    )
    logger.info(msg)
    return True, msg, stats


def get_excel_preview(path: str, rows: int = 5) -> Tuple[bool, Any, str]:
    try:
        df = _read_excel_df(path).head(rows)
        df = _normalise_columns(df)
        df = _deduplicate_columns(df)
        df = df.fillna("")
        return True, df, ""
    except Exception as exc:
        return False, None, str(exc)


def get_recognised_columns(path: str) -> Tuple[List[str], List[str]]:
    """Return (mapped_cols, unmapped_cols) for a given Excel file."""
    try:
        df = _read_excel_df(path).head(0)
    except Exception:
        return [], []
    slugged  = [_slug(c) for c in df.columns]
    mapped   = [s for s in slugged if s in COLUMN_ALIASES]
    unmapped = [s for s in slugged if s not in COLUMN_ALIASES and s not in _IGNORE_COLS]
    return mapped, unmapped


def export_students_excel(path: str, students: List[Dict] = None) -> Tuple[bool, str]:
    """Export students to xlsx.

    If *students* is provided, only those records are exported (e.g. the
    currently filtered view). Otherwise all students in the DB are exported.
    Column headers use FIELD_LABELS display names so the file can be
    re-imported via import_excel() without any manual column renaming.
    """
    try:
        if students is None:
            students = db.get_all_students()
        data = [{f: s.get(f, "") for f in STUDENT_FIELDS} for s in students]
        df = pd.DataFrame(data, columns=STUDENT_FIELDS)
        df.rename(columns=FIELD_LABELS, inplace=True)

        col_widths = [14, 26, 22, 20, 12, 10, 26, 16, 30, 16]

        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Students")
            ws = writer.sheets["Students"]
            hdr_fill = PatternFill("solid", fgColor="1F3864")
            hdr_font = Font(bold=True, color="FFFFFF", size=11)
            for col_idx in range(1, len(df.columns) + 1):
                cell = ws.cell(1, col_idx)
                cell.font = hdr_font
                cell.fill = hdr_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                ws.column_dimensions[cell.column_letter].width = col_widths[col_idx - 1]
            ws.row_dimensions[1].height = 22

        return True, f"Exported {len(data)} student(s)."
    except Exception as exc:
        logger.exception("export_students_excel failed: %s", exc)
        return False, str(exc)
