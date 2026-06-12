"""
database.py - SQLite database management for student records
"""
import sqlite3
import logging
from contextlib import contextmanager
from typing import List, Dict, Optional, Any
from config import DB_PATH, STUDENT_FIELDS
from utils import clean_phone

logger = logging.getLogger(__name__)

# ── Semester normalisation ──────────────────────────────────────────────────
# Canonical storage is a plain integer string "1"–"8".
# Every text variant found in Excel imports or older data maps here.
_SEM_NORM: Dict[str, str] = {
    # ordinal short: "1st Sem" / "1st Semester"
    **{f"{o} sem":      str(n) for n, o in {1:"1st",2:"2nd",3:"3rd",4:"4th",
                                              5:"5th",6:"6th",7:"7th",8:"8th"}.items()},
    **{f"{o} semester": str(n) for n, o in {1:"1st",2:"2nd",3:"3rd",4:"4th",
                                              5:"5th",6:"6th",7:"7th",8:"8th"}.items()},
    # word forms: "first" / "first semester"
    **{w:               str(n) for n, w in {1:"first",2:"second",3:"third",4:"fourth",
                                              5:"fifth",6:"sixth",7:"seventh",8:"eighth"}.items()},
    **{f"{w} semester": str(n) for n, w in {1:"first",2:"second",3:"third",4:"fourth",
                                              5:"fifth",6:"sixth",7:"seventh",8:"eighth"}.items()},
    # GUI display labels: "Yr 1 – Sem 1"
    "yr 1 – sem 1": "1",  "yr 1 – sem 2": "2",
    "yr 2 – sem 3": "3",  "yr 2 – sem 4": "4",
    "yr 3 – sem 5": "5",  "yr 3 – sem 6": "6",
    "yr 4 – sem 7": "7",  "yr 4 – sem 8": "8",
}
_CANONICAL_SEMS = {"1", "2", "3", "4", "5", "6", "7", "8"}


def normalize_semester(val: str) -> str:
    """Return canonical semester string '1'–'8'; leaves value unchanged if unrecognised."""
    v = str(val or "").strip()
    if v in _CANONICAL_SEMS:
        return v
    return _SEM_NORM.get(v.lower(), v)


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
    _migrate_phone_numbers()
    _migrate_semester_values()


def _migrate_semester_values() -> None:
    """Normalise existing semester text variants to canonical '1'–'8' integer strings."""
    with _conn() as con:
        rows = con.execute(
            "SELECT student_id, semester FROM students "
            "WHERE semester IS NOT NULL AND semester != ''"
        ).fetchall()
        updated = 0
        for row in rows:
            normed = normalize_semester(str(row["semester"]))
            if normed != str(row["semester"]):
                con.execute(
                    "UPDATE students SET semester=? WHERE student_id=?",
                    (normed, row["student_id"]),
                )
                updated += 1
    if updated:
        logger.info("Normalised %d semester value(s) to integer strings.", updated)


def _migrate_phone_numbers() -> None:
    """One-time fix: strip float .0 suffix from any phone numbers already in the DB."""
    with _conn() as con:
        rows = con.execute(
            "SELECT student_id, phone FROM students WHERE phone LIKE '%.0'"
        ).fetchall()
        for row in rows:
            fixed = clean_phone(row["phone"])
            if fixed != row["phone"]:
                con.execute(
                    "UPDATE students SET phone=? WHERE student_id=?",
                    (fixed, row["student_id"]),
                )
    if rows:
        logger.info("Migrated %d phone number(s) — removed float .0 suffix.", len(rows))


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
                        normalize_semester(str(rec.get("semester", ""))),
                        str(rec.get("batch", "")),
                        str(rec.get("address", "")),
                        clean_phone(str(rec.get("phone", ""))),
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
                        normalize_semester(str(rec.get("semester", ""))),
                        str(rec.get("batch", "")),
                        str(rec.get("address", "")),
                        clean_phone(str(rec.get("phone", ""))),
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
            vals = [str(data.get(f, "")) for f in STUDENT_FIELDS]
            phone_idx = STUDENT_FIELDS.index("phone")
            vals[phone_idx] = clean_phone(vals[phone_idx])
            sem_idx = STUDENT_FIELDS.index("semester")
            vals[sem_idx] = normalize_semester(vals[sem_idx])
            con.execute(
                """INSERT INTO students
                   (student_id,name,faculty,program,semester,
                    batch,address,phone,email,dob)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                tuple(vals),
            )
        return True
    except sqlite3.IntegrityError:
        return False


def update_student(original_id: str, data: Dict[str, Any]) -> bool:
    try:
        with _conn() as con:
            vals = [str(data.get(f, "")) for f in STUDENT_FIELDS]
            phone_idx = STUDENT_FIELDS.index("phone")
            vals[phone_idx] = clean_phone(vals[phone_idx])
            sem_idx = STUDENT_FIELDS.index("semester")
            vals[sem_idx] = normalize_semester(vals[sem_idx])
            con.execute(
                """UPDATE students SET
                   student_id=?, name=?, faculty=?, program=?,
                   semester=?, batch=?, address=?, phone=?, email=?, dob=?,
                   updated_at=datetime('now')
                   WHERE student_id=?""",
                (*vals, original_id),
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


def search_and_filter_students(query: str = "", faculty: str = "", program: str = "",
                               semester: str = "", batch: str = "") -> List[Dict]:
    conditions, params = [], []
    if query:
        q = f"%{query}%"
        conditions.append(
            "(name LIKE ? OR student_id LIKE ? OR faculty LIKE ?"
            " OR program LIKE ? OR batch LIKE ? OR email LIKE ?)"
        )
        params.extend([q, q, q, q, q, q])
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
                semester    INTEGER DEFAULT NULL,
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
    _migrate_add_semester_to_marks()


def _migrate_add_semester_to_marks() -> None:
    """Add semester column to internal_marks if missing; backfill from subjects.db."""
    import os as _os
    from config import DATA_DIR as _DATA_DIR
    subjects_db_path = _os.path.join(_DATA_DIR, "subjects.db")

    with _conn() as con:
        cols = {row[1] for row in con.execute("PRAGMA table_info(internal_marks)").fetchall()}
        if "semester" not in cols:
            con.execute("ALTER TABLE internal_marks ADD COLUMN semester INTEGER DEFAULT NULL")
            logger.info("Added 'semester' column to internal_marks.")
        # Always ensure the index exists (safe on fresh install and upgrades alike)
        con.execute(
            "CREATE INDEX IF NOT EXISTS idx_marks_semester ON internal_marks(semester)"
        )

        null_codes = [
            r[0] for r in con.execute(
                "SELECT DISTINCT course_code FROM internal_marks WHERE semester IS NULL"
            ).fetchall()
        ]
        if not null_codes or not _os.path.exists(subjects_db_path):
            return

        import sqlite3 as _sqlite3
        subj_con = _sqlite3.connect(subjects_db_path)
        subj_con.row_factory = _sqlite3.Row
        backfilled = 0
        for cc in null_codes:
            sem_num = None
            for tbl in ("new_syllabus", "old_syllabus"):
                try:
                    r = subj_con.execute(
                        f"SELECT semester FROM {tbl} WHERE course_code = ?", (cc,)
                    ).fetchone()
                    if r:
                        sem_num = int(r[0])
                        break
                except Exception:
                    continue
            if sem_num is not None:
                con.execute(
                    "UPDATE internal_marks SET semester=? WHERE course_code=? AND semester IS NULL",
                    (sem_num, cc),
                )
                backfilled += 1
        subj_con.close()

    if backfilled:
        logger.info("Backfilled semester for %d course code(s) in internal_marks.", backfilled)


def upsert_mark(student_id: str, course_code: str, semester_num: Optional[int],
                assignment: int, attendance: int, examination: int) -> None:
    with _conn() as con:
        con.execute("""
            INSERT INTO internal_marks
                (student_id, course_code, semester, assignment, attendance, examination)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(student_id, course_code) DO UPDATE SET
                semester    = COALESCE(excluded.semester, semester),
                assignment  = excluded.assignment,
                attendance  = excluded.attendance,
                examination = excluded.examination,
                updated_at  = datetime('now')
        """, (student_id, course_code, semester_num, assignment, attendance, examination))


def get_marks_for_subject(course_code: str, semester: str = "", batch: str = "",
                          history_mode: bool = False) -> List[Dict]:
    """
    Normal mode  — LEFT JOIN filtered by students.semester (current enrolment).
                   Includes students with no marks yet so entries can be made.
    History mode — INNER JOIN filtered by internal_marks.semester (value at time of save).
                   Returns students with recorded marks for that semester even after
                   they have advanced to a higher semester.
    """
    with _conn() as con:
        if history_mode:
            join_extra = ""
            params: List[Any] = [course_code]
            if semester:
                try:
                    join_extra = " AND m.semester = ?"
                    params.append(int(semester))
                except ValueError:
                    pass
            where_parts = ["1=1"]
            if batch:
                where_parts.append("s.batch = ?")
                params.append(batch)
            rows = con.execute(f"""
                SELECT s.student_id, s.name, s.semester, s.batch,
                       m.assignment, m.attendance, m.examination,
                       m.assignment + m.attendance + m.examination AS total
                FROM students s
                JOIN internal_marks m
                    ON s.student_id = m.student_id AND m.course_code = ?{join_extra}
                WHERE {" AND ".join(where_parts)}
                ORDER BY s.name
            """, params).fetchall()
        else:
            conditions = ["1=1"]
            params: List[Any] = [course_code]
            if batch:
                # Batch explicitly selected: show all students in that batch.
                # The semester field on student records is often stale (not updated
                # when students advance), so filtering by batch year is more reliable.
                conditions.append("s.batch = ?")
                params.append(batch)
            elif semester:
                # No batch chosen: fall back to semester enrollment filter.
                conditions.append("s.semester = ?")
                params.append(semester)
            rows = con.execute(f"""
                SELECT s.student_id, s.name, s.semester, s.batch,
                       COALESCE(m.assignment,  0) AS assignment,
                       COALESCE(m.attendance,  0) AS attendance,
                       COALESCE(m.examination, 0) AS examination,
                       COALESCE(m.assignment, 0) + COALESCE(m.attendance, 0)
                           + COALESCE(m.examination, 0) AS total,
                       CASE WHEN m.student_id IS NOT NULL THEN 1 ELSE 0 END AS has_marks
                FROM students s
                LEFT JOIN internal_marks m
                    ON s.student_id = m.student_id AND m.course_code = ?
                WHERE {" AND ".join(conditions)}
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


def get_qualified_batches(sem_num: int, primary_batch: int) -> List[str]:
    """Return batches eligible for sem_num, newest first.

    A batch qualifies when any of these is true:
    1. Its year matches primary_batch (current-year logic: who should be here now).
    2. DB semester >= sem_num - 1 — the batch has advanced to at least the semester
                                     immediately before sem_num, meaning they have
                                     completed or are currently working on sem_num.
                                     This single range condition replaces narrow ±1
                                     point checks and ensures that a batch available
                                     in semester K is also available in every earlier
                                     semester (1 … K).
    3. Has marks recorded for sem_num — historical access regardless of DB semester.
    """
    with _conn() as con:
        rows = con.execute("""
            SELECT DISTINCT s.batch
            FROM students s
            WHERE s.batch IS NOT NULL AND s.batch != ''
              AND (
                  CAST(s.batch AS INTEGER) = ?
                  OR (
                      s.semester IS NOT NULL AND s.semester != ''
                      AND CAST(s.semester AS INTEGER) >= ?
                  )
                  OR EXISTS (
                      SELECT 1 FROM internal_marks m
                      WHERE m.student_id = s.student_id
                        AND m.semester = ?
                  )
              )
            ORDER BY CAST(s.batch AS INTEGER) DESC
        """, (primary_batch, sem_num - 1, sem_num)).fetchall()
    return [r[0] for r in rows]


def get_batches_with_marks(semester_num: int) -> List[str]:
    """Distinct batches that have marks recorded for the given semester number."""
    with _conn() as con:
        rows = con.execute("""
            SELECT DISTINCT s.batch
            FROM students s
            JOIN internal_marks m ON s.student_id = m.student_id
            WHERE m.semester = ? AND s.batch IS NOT NULL AND s.batch != ''
            ORDER BY s.batch
        """, (semester_num,)).fetchall()
    return [r[0] for r in rows]
