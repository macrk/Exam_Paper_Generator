"""
excel_import.py - Excel (.xlsx) to SQLite import logic
"""
import logging
import pandas as pd
from typing import Tuple, Dict, Any
from config import STUDENT_FIELDS
import database as db

logger = logging.getLogger(__name__)

COLUMN_ALIASES = {
    "id":           "student_id",
    "studentid":    "student_id",
    "student_id":   "student_id",
    "rollno":       "student_id",
    "roll_no":      "student_id",
    "fullname":     "name",
    "full_name":    "name",
    "studentname":  "name",
    "student_name": "name",
    "name":         "name",
    "faculty":      "faculty",
    "program":      "program",
    "course":       "program",
    "semester":     "semester",
    "sem":          "semester",
    "batch":        "batch",
    "year":         "batch",
    "address":      "address",
    "phone":        "phone",
    "mobile":       "phone",
    "contact":      "phone",
    "email":        "email",
    "dob":          "dob",
    "dateofbirth":  "dob",
    "date_of_birth":"dob",
    "birthdate":    "dob",
}


def _normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]
    rename_map = {c: COLUMN_ALIASES[c] for c in df.columns if c in COLUMN_ALIASES}
    return df.rename(columns=rename_map)


def import_excel(path: str) -> Tuple[bool, str, Dict[str, Any]]:
    try:
        df = pd.read_excel(path, dtype=str)
    except Exception as exc:
        return False, f"Cannot read Excel file: {exc}", {}

    if df.empty:
        return False, "Excel file contains no data.", {}

    df = _normalise_columns(df)
    df = df.fillna("")

    if "student_id" not in df.columns:
        return False, (
            "Excel file must have a column for Student ID. "
            "Accepted names: id, student_id, rollno, roll_no."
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
        df = pd.read_excel(path, dtype=str, nrows=rows)
        df = _normalise_columns(df).fillna("")
        return True, df, ""
    except Exception as exc:
        return False, None, str(exc)
