"""
database.py - SQLite database management for student records
"""
import sqlite3
import logging
from contextlib import contextmanager
from typing import List, Dict, Optional, Any
from config import DB_PATH, STUDENT_FIELDS

logger = logging.getLogger(__name__)


@contextmanager
def _conn():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA foreign_keys=ON")
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def init_db() -> None:
    with _conn() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS students (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id  TEXT    NOT NULL UNIQUE,
                name        TEXT    NOT NULL,
                faculty     TEXT,
                program     TEXT,
                semester    TEXT,
                batch       TEXT,
                address     TEXT,
                phone       TEXT,
                email       TEXT,
                dob         TEXT,
                created_at  TEXT    DEFAULT (datetime('now')),
                updated_at  TEXT    DEFAULT (datetime('now'))
            )
        """)
        con.execute("""
            CREATE INDEX IF NOT EXISTS idx_students_name
            ON students(name)
        """)
    logger.info("Database initialised at %s", DB_PATH)


def upsert_students(records: List[Dict[str, Any]]) -> Dict[str, int]:
    inserted = updated = skipped = 0
    with _conn() as con:
        for rec in records:
            sid = str(rec.get("student_id", "")).strip()
            if not sid:
                skipped += 1
                continue
            row = con.execute(
                "SELECT id FROM students WHERE student_id=?", (sid,)
            ).fetchone()
            if row is None:
                con.execute(
                    """INSERT INTO students
                       (student_id,name,faculty,program,semester,
                        batch,address,phone,email,dob)
                       VALUES (?,?,?,?,?,?,?,?,?,?)""",
                    (
                        sid,
                        str(rec.get("name", "")),
                        str(rec.get("faculty", "")),
                        str(rec.get("program", "")),
                        str(rec.get("semester", "")),
                        str(rec.get("batch", "")),
                        str(rec.get("address", "")),
                        str(rec.get("phone", "")),
                        str(rec.get("email", "")),
                        str(rec.get("dob", "")),
                    ),
                )
                inserted += 1
            else:
                con.execute(
                    """UPDATE students SET
                       name=?, faculty=?, program=?, semester=?,
                       batch=?, address=?, phone=?, email=?, dob=?,
                       updated_at=datetime('now')
                       WHERE student_id=?""",
                    (
                        str(rec.get("name", "")),
                        str(rec.get("faculty", "")),
                        str(rec.get("program", "")),
                        str(rec.get("semester", "")),
                        str(rec.get("batch", "")),
                        str(rec.get("address", "")),
                        str(rec.get("phone", "")),
                        str(rec.get("email", "")),
                        str(rec.get("dob", "")),
                        sid,
                    ),
                )
                updated += 1
    return {"inserted": inserted, "updated": updated, "skipped": skipped}


def get_all_students() -> List[Dict]:
    with _conn() as con:
        rows = con.execute(
            "SELECT * FROM students ORDER BY name"
        ).fetchall()
    return [dict(r) for r in rows]


def search_students(query: str) -> List[Dict]:
    q = f"%{query}%"
    with _conn() as con:
        rows = con.execute(
            """SELECT * FROM students
               WHERE name LIKE ? OR student_id LIKE ?
                  OR faculty LIKE ? OR program LIKE ?
                  OR batch LIKE ? OR email LIKE ?
               ORDER BY name""",
            (q, q, q, q, q, q),
        ).fetchall()
    return [dict(r) for r in rows]


def filter_students(faculty: str = "", program: str = "", semester: str = "", batch: str = "") -> List[Dict]:
    conditions, params = [], []
    for col, val in (("faculty", faculty), ("program", program),
                     ("semester", semester), ("batch", batch)):
        if val:
            conditions.append(f"{col}=?")
            params.append(val)
    where = f"WHERE {' AND '.join(conditions)}" if conditions else ""
    with _conn() as con:
        rows = con.execute(
            f"SELECT * FROM students {where} ORDER BY name", params
        ).fetchall()
    return [dict(r) for r in rows]


def get_student(student_id: str) -> Optional[Dict]:
    with _conn() as con:
        row = con.execute(
            "SELECT * FROM students WHERE student_id=?", (student_id,)
        ).fetchone()
    return dict(row) if row else None


def add_student(data: Dict[str, Any]) -> bool:
    try:
        with _conn() as con:
            con.execute(
                """INSERT INTO students
                   (student_id,name,faculty,program,semester,
                    batch,address,phone,email,dob)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                tuple(str(data.get(f, "")) for f in STUDENT_FIELDS),
            )
        return True
    except sqlite3.IntegrityError:
        return False


def update_student(original_id: str, data: Dict[str, Any]) -> bool:
    try:
        with _conn() as con:
            con.execute(
                """UPDATE students SET
                   student_id=?, name=?, faculty=?, program=?,
                   semester=?, batch=?, address=?, phone=?, email=?, dob=?,
                   updated_at=datetime('now')
                   WHERE student_id=?""",
                (*[str(data.get(f, "")) for f in STUDENT_FIELDS], original_id),
            )
        return True
    except sqlite3.IntegrityError:
        return False


def delete_student(student_id: str) -> bool:
    with _conn() as con:
        cur = con.execute(
            "DELETE FROM students WHERE student_id=?", (student_id,)
        )
    return cur.rowcount > 0


def get_distinct_values(column: str) -> List[str]:
    safe_cols = {"faculty", "program", "semester", "batch"}
    if column not in safe_cols:
        return []
    with _conn() as con:
        rows = con.execute(
            f"SELECT DISTINCT {column} FROM students WHERE {column}!='' ORDER BY {column}"
        ).fetchall()
    return [r[0] for r in rows]


def get_student_count() -> int:
    with _conn() as con:
        return con.execute("SELECT COUNT(*) FROM students").fetchone()[0]
