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


# ─────────────────────────── Internal Marks ────────────────────────────────

def init_marks_db() -> None:
    with _conn() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS internal_marks (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id  TEXT    NOT NULL,
                course_code TEXT    NOT NULL,
                assignment  INTEGER NOT NULL DEFAULT 0,
                attendance  INTEGER NOT NULL DEFAULT 0,
                examination INTEGER NOT NULL DEFAULT 0,
                created_at  TEXT    DEFAULT (datetime('now')),
                updated_at  TEXT    DEFAULT (datetime('now')),
                UNIQUE(student_id, course_code)
            )
        """)
        con.execute("""
            CREATE INDEX IF NOT EXISTS idx_marks_course
            ON internal_marks(course_code)
        """)
    logger.info("Internal marks table initialised")


def upsert_mark(student_id: str, course_code: str,
                assignment: int, attendance: int, examination: int) -> None:
    with _conn() as con:
        con.execute("""
            INSERT INTO internal_marks
                (student_id, course_code, assignment, attendance, examination)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(student_id, course_code) DO UPDATE SET
                assignment  = excluded.assignment,
                attendance  = excluded.attendance,
                examination = excluded.examination,
                updated_at  = datetime('now')
        """, (student_id, course_code, assignment, attendance, examination))


def get_marks_for_subject(course_code: str, semester: str = "", batch: str = "",
                          history_mode: bool = False) -> List[Dict]:
    """Return students with their marks for course_code via LEFT JOIN.

    history_mode=True skips the semester filter so students who have since
    advanced to a higher semester still appear against their old marks.
    """
    conditions = ["1=1"]
    params: List[Any] = [course_code]
    if semester and not history_mode:
        conditions.append("s.semester = ?")
        params.append(semester)
    if batch:
        conditions.append("s.batch = ?")
        params.append(batch)
    where = " AND ".join(conditions)
    with _conn() as con:
        rows = con.execute(f"""
            SELECT s.student_id, s.name, s.semester, s.batch,
                   COALESCE(m.assignment,  0) AS assignment,
                   COALESCE(m.attendance,  0) AS attendance,
                   COALESCE(m.examination, 0) AS examination,
                   COALESCE(m.assignment,0) + COALESCE(m.attendance,0)
                       + COALESCE(m.examination,0) AS total
            FROM students s
            LEFT JOIN internal_marks m
                ON s.student_id = m.student_id AND m.course_code = ?
            WHERE {where}
            ORDER BY s.name
        """, params).fetchall()
    return [dict(r) for r in rows]


def get_student_marks(student_id: str) -> List[Dict]:
    """All mark entries for one student across all subjects."""
    with _conn() as con:
        rows = con.execute("""
            SELECT course_code, assignment, attendance, examination,
                   assignment + attendance + examination AS total,
                   updated_at
            FROM internal_marks
            WHERE student_id = ?
            ORDER BY course_code
        """, (student_id,)).fetchall()
    return [dict(r) for r in rows]


def get_courses_with_marks() -> List[str]:
    """Distinct course codes that have at least one mark entered."""
    with _conn() as con:
        rows = con.execute(
            "SELECT DISTINCT course_code FROM internal_marks ORDER BY course_code"
        ).fetchall()
    return [r[0] for r in rows]
