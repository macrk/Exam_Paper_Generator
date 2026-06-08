"""
excel_import.py - Excel (.xlsx) to SQLite import logic
"""
import logging
import re
import pandas as pd
from typing import Tuple, Dict, Any
from config import STUDENT_FIELDS
import database as db

logger = logging.getLogger(__name__)

COLUMN_ALIASES = {
    "id":                   "student_id",
    "studentid":            "student_id",
    "student_id":           "student_id",
    "rollno":               "student_id",
    "roll_no":              "student_id",
    "school_student_id":    "student_id",
    "university_regis_no":  "student_id",
    "university_exam_symbol_no": "student_id",
    "fullname":             "name",
    "full_name":            "name",
    "studentname":          "name",
    "student_name":         "name",
    "name":                 "name",
    "faculty":              "faculty",
    "program":              "program",
    "course":               "program",
    "program_semester":     "program_semester",
    "semester":             "semester",
    "sem":                  "semester",
    "batch":                "batch",
    "year":                 "batch",
    "section":              "batch",
    "address":              "address",
    "phone":                "phone",
    "mobile":               "phone",
    "contact":              "phone",
    "email":                "email",
    "dob":                  "dob",
    "dateofbirth":          "dob",
    "date_of_birth":        "dob",
    "birthdate":            "dob",
}


def _normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    normalized = []
    for col in df.columns:
        name = str(col).strip().lower()
        name = re.sub(r"[^0-9a-z]+", "_", name)
        name = re.sub(r"_+", "_", name).strip("_")
        normalized.append(name)

    df.columns = normalized
    rename_map = {c: COLUMN_ALIASES[c] for c in df.columns if c in COLUMN_ALIASES}
    return df.rename(columns=rename_map)


def _parse_program_semester(value: str) -> Dict[str, str]:
    value = str(value).strip()
    if not value:
        return {"program": "", "semester": "", "batch": ""}

    tokens = [tok for tok in re.split(r"\s+", value) if tok]
    program = semester = batch = ""

    if len(tokens) >= 4 and tokens[-1].isdigit() and tokens[-2].lower() == "sem":
        program = " ".join(tokens[:-3])
        semester = " ".join(tokens[-3:-1])
        batch = tokens[-1]
    elif len(tokens) >= 3 and tokens[-1].isdigit():
        program = " ".join(tokens[:-2])
        semester = tokens[-2]
        batch = tokens[-1]
    elif len(tokens) >= 2:
        program = tokens[0]
        semester = " ".join(tokens[1:])
    else:
        program = tokens[0]

    return {"program": program, "semester": semester, "batch": batch}


def _prepare_records(df: pd.DataFrame) -> pd.DataFrame:
    if "program_semester" in df.columns:
        parsed = df["program_semester"].fillna("").astype(str).apply(_parse_program_semester)
        if "program" not in df.columns:
            df["program"] = ""
        if "semester" not in df.columns:
            df["semester"] = ""
        if "batch" not in df.columns:
            df["batch"] = ""

        for idx, values in parsed.items():
            if not str(df.at[idx, "program"]).strip():
                df.at[idx, "program"] = values["program"]
            if not str(df.at[idx, "semester"]).strip():
                df.at[idx, "semester"] = values["semester"]
            if not str(df.at[idx, "batch"]).strip():
                df.at[idx, "batch"] = values["batch"]

    return df


def import_excel(path: str) -> Tuple[bool, str, Dict[str, Any]]:
    try:
        df = pd.read_excel(path, dtype=str)
    except Exception as exc:
        return False, f"Cannot read Excel file: {exc}", {}

    if df.empty:
        return False, "Excel file contains no data.", {}

    df = _normalise_columns(df)
    df = df.fillna("")
    df = _prepare_records(df)

    if "student_id" not in df.columns or df["student_id"].astype(str).str.strip().eq("").all():
        return False, (
            "Excel file must contain a Student ID column. "
            "Accepted names include: School Student ID, University Regis. No, University Exam Symbol No., id, student_id, rollno, roll_no."
        ), {}

    records = df.to_dict(orient="records")
    stats = db.upsert_students(records)

    msg = (
        f"Import complete — {stats['inserted']} inserted, {stats['updated']} updated, {stats['skipped']} skipped."
    )
    logger.info(msg)
    return True, msg, stats


def get_excel_preview(path: str, rows: int = 5) -> Tuple[bool, Any, str]:
    try:
        df = pd.read_excel(path, dtype=str, nrows=rows)
        df = _normalise_columns(df).fillna("")
        return True, df, ""
    except Exception as exc:
        return False, None, str(exc)
