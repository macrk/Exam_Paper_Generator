"""
attendance_engine.py — Parse daily student-attendance exports and compute
semester / subject / student statistics for the dashboard.

Input files: data/*_Atten.xls — HTML tables exported by the college system,
one row per student × subject. Date columns are in B.S. format (YYYY/MM/DD)
with cell values P = present, A = absent, '-' = no class that day.
The semester number is inferred from the file name (e.g. BCA_2nd_Atten.xls → 2).
"""
import os
import re
import logging
from typing import Dict, List, Optional

import pandas as pd

from config import DATA_DIR

logger = logging.getLogger(__name__)

_SEM_RE         = re.compile(r"(\d)\s*(?:st|nd|rd|th)", re.IGNORECASE)
_DATE_RE        = re.compile(r"^\d{4}/\d{2}/\d{2}$")
_TRAILING_ID_RE = re.compile(r"\s*\d{4,}$")   # "Aakriti Shrestha 8250009" → name only


def list_attendance_files() -> Dict[int, str]:
    """Semester number → path for every data/*_Atten.xls file (auto-detected)."""
    found: Dict[int, str] = {}
    if not os.path.isdir(DATA_DIR):
        return found
    for fn in sorted(os.listdir(DATA_DIR)):
        if not fn.lower().endswith("_atten.xls"):
            continue
        m = _SEM_RE.search(fn)
        if not m:
            logger.warning("Cannot infer semester from attendance file name: %s", fn)
            continue
        found[int(m.group(1))] = os.path.join(DATA_DIR, fn)
    return dict(sorted(found.items()))


def _pct(present: int, held: int) -> Optional[float]:
    return round(present * 100.0 / held, 1) if held else None


def load_semester(path: str) -> Dict:
    """Parse one attendance file into subject and student statistics.

    Returns:
        dates       — all date column labels (B.S.)
        last_date   — most recent date column
        class_days  — days on which at least one subject held a class
        subjects    — [{subject, days, present, held, pct}]
        students    — [{school_id, name, present, held, pct,
                        subjects: {subject_name: pct or None}}],
                      sorted by pct ascending (None last)
    """
    df = pd.read_html(path)[0]
    df.columns = [str(c).strip() for c in df.columns]
    date_cols = [c for c in df.columns if _DATE_RE.match(c)]
    if "Student Name" not in df.columns or "Subject" not in df.columns or not date_cols:
        raise ValueError("Unrecognised attendance file layout")

    students: Dict[str, Dict] = {}
    subjects: Dict[str, Dict] = {}

    for _, row in df.iterrows():
        raw_name = str(row["Student Name"]).strip()
        name = _TRAILING_ID_RE.sub("", raw_name).strip() or raw_name
        sid  = str(row.get("School ID", "") or "").strip()
        key  = sid or raw_name
        subj = str(row["Subject"]).strip()

        marks   = [str(row[c]).strip().upper() for c in date_cols]
        present = marks.count("P")
        held    = present + marks.count("A")

        stu = students.setdefault(key, {
            "school_id": sid, "name": name,
            "present": 0, "held": 0, "subjects": {},
        })
        stu["present"] += present
        stu["held"]    += held
        stu["subjects"][subj] = _pct(present, held)

        sub = subjects.setdefault(subj, {"present": 0, "held": 0, "days": set()})
        sub["present"] += present
        sub["held"]    += held
        for col, mk in zip(date_cols, marks):
            if mk in ("P", "A"):
                sub["days"].add(col)

    subject_rows = sorted(
        (
            {
                "subject": s,
                "days": len(d["days"]),
                "present": d["present"],
                "held": d["held"],
                "pct": _pct(d["present"], d["held"]),
            }
            for s, d in subjects.items()
        ),
        key=lambda r: r["subject"],
    )
    student_rows = sorted(
        ({**stu, "pct": _pct(stu["present"], stu["held"])} for stu in students.values()),
        key=lambda r: (r["pct"] is None, r["pct"]),
    )
    all_class_days = set().union(*(d["days"] for d in subjects.values())) if subjects else set()

    return {
        "path": path,
        "mtime": os.path.getmtime(path),
        "dates": date_cols,
        "last_date": date_cols[-1],
        "class_days": len(all_class_days),
        "subjects": subject_rows,
        "students": student_rows,
    }


def load_all() -> Dict[int, Dict]:
    """Load every detected attendance file. Files that fail to parse are skipped."""
    out: Dict[int, Dict] = {}
    for sem, path in list_attendance_files().items():
        try:
            data = load_semester(path)
            data["semester"] = sem
            out[sem] = data
        except Exception as exc:
            logger.exception("Cannot parse attendance file %s: %s", path, exc)
    return out
