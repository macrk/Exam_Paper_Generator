"""
debug_marks_query.py
Run from Exam_Paper_Generator/ to test every combination in the Marks panel query logic.
Usage:  python debug_marks_query.py
"""
import sys, os, sqlite3
sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(__file__))

import database as db
import marks_engine as me
from config import NEPALI_YEAR, DB_PATH

SEP  = "-" * 78
SEP2 = "=" * 78

def fmt(n):
    return str(n).rjust(4)

def status_label(normal, hist):
    if normal == 0:
        return "!! NO STUDENTS IN NORMAL"
    if hist > normal:
        return "BUG: HISTORY > NORMAL"
    if hist == normal:
        return "OK  (all have marks)"
    if hist == 0:
        return ">>  fresh / no marks yet"
    return f"~~  partial ({hist}/{normal})"

ISSUES = []

# ============================================================
# SECTION 1 - DB snapshot
# ============================================================
print(SEP2)
print("  SECTION 1 - DB SNAPSHOT")
print(SEP2)

all_students = db.get_all_students()
print(f"Total students: {len(all_students)}")

with sqlite3.connect(DB_PATH) as con:
    con.row_factory = sqlite3.Row
    batch_sem = con.execute("""
        SELECT batch, semester, COUNT(*) as n
        FROM students
        WHERE batch != '' AND semester != ''
        GROUP BY batch, semester
        ORDER BY CAST(batch AS INTEGER) DESC, CAST(semester AS INTEGER)
    """).fetchall()
    total_marks = con.execute("SELECT COUNT(*) FROM internal_marks").fetchone()[0]
    mark_sem = con.execute("""
        SELECT semester, COUNT(*) as n,
               COUNT(DISTINCT student_id) as students,
               COUNT(DISTINCT course_code) as courses
        FROM internal_marks
        WHERE semester IS NOT NULL
        GROUP BY semester ORDER BY semester
    """).fetchall()
    null_sem_count = con.execute(
        "SELECT COUNT(*) FROM internal_marks WHERE semester IS NULL"
    ).fetchone()[0]

print("\nStudents per batch x semester (from students table):")
for r in batch_sem:
    print(f"  Batch {r['batch']:6}  Sem {r['semester']}  ->  {r['n']} students")

print(f"\nTotal mark rows in internal_marks: {total_marks}  (NULL semester: {null_sem_count})")
print("\nMark rows per semester in internal_marks:")
for r in mark_sem:
    print(f"  Sem {r['semester']}  ->  {r['n']} rows,  {r['students']} students,  {r['courses']} subjects")

# ============================================================
# SECTION 2 - get_qualified_batches for each semester
# ============================================================
print()
print(SEP2)
print("  SECTION 2 - get_qualified_batches() per semester")
print(SEP2)

all_sems = me.get_semesters()
print(f"NEPALI_YEAR = {NEPALI_YEAR}")
print()
for sem_num in all_sems:
    primary = me.expected_batch_for_semester(sem_num)
    batches = db.get_qualified_batches(sem_num, primary)
    label = me.sem_display_label(sem_num)
    print(f"  {label:<20}  primary_batch={primary}  -> qualified: {batches or '(none)'}")

# ============================================================
# SECTION 3 - Normal vs History mode per Semester x Batch x Subject
# ============================================================
print()
print(SEP2)
print("  SECTION 3 - Normal vs History mode for every Semester x Batch x Subject")
print(SEP2)

for sem_num in all_sems:
    primary = me.expected_batch_for_semester(sem_num)
    batches = db.get_qualified_batches(sem_num, primary)
    if not batches:
        batches = sorted({s["batch"] for s in all_students if s.get("batch")})

    label  = me.sem_display_label(sem_num)
    sem_db = str(sem_num)
    print(f"\n{SEP}")
    print(f"  {label}")
    print(SEP)

    for batch in batches:
        table = me.syllabus_for_batch(batch)
        subjs = me.get_subjects(sem_num, table)
        if not subjs:
            print(f"  Batch {batch} ({table}): NO SUBJECTS FOUND")
            ISSUES.append((label, batch, "---", "No subjects in syllabus"))
            continue

        print(f"\n  Batch {batch} ({table}) - {len(subjs)} subject(s)")
        for s in subjs:
            cc = s["course_code"]
            try:
                n_rows = db.get_marks_for_subject(cc, semester=sem_db, batch=batch, history_mode=False)
                h_rows = db.get_marks_for_subject(cc, semester=sem_db, batch=batch, history_mode=True)
            except Exception as exc:
                print(f"    {cc:<12} ERROR: {exc}")
                ISSUES.append((label, batch, cc, f"Query error: {exc}"))
                continue

            n, h = len(n_rows), len(h_rows)
            stat = status_label(n, h)

            if n == 0:
                ISSUES.append((label, batch, cc, "Normal mode returned 0 rows"))
            if h > n:
                ISSUES.append((label, batch, cc, f"History ({h}) > Normal ({n}) - impossible"))

            # Check for rows where semester stored in internal_marks != expected
            wrong_sem = 0
            if h > 0:
                with sqlite3.connect(DB_PATH) as con:
                    for row in h_rows:
                        r = con.execute(
                            "SELECT semester FROM internal_marks WHERE student_id=? AND course_code=?",
                            (row["student_id"], cc)
                        ).fetchone()
                        if r and r[0] != sem_num:
                            wrong_sem += 1

            sem_warn = f"  WARN: {wrong_sem} wrong-semester rows" if wrong_sem else ""
            mark_range = ""
            if h > 0:
                totals = [r["total"] for r in h_rows]
                mark_range = f"  marks: {min(totals)}-{max(totals)}"

            print(f"    {cc:<12} normal:{fmt(n)}  hist:{fmt(h)}  {stat}{sem_warn}{mark_range}")

# ============================================================
# SECTION 4 - Fallback cases (hist=0 but normal>0)
# ============================================================
print()
print(SEP2)
print("  SECTION 4 - Fallback cases (history=0 but normal>0)")
print(SEP2)
print("  These subjects would have shown empty table in history mode.")
print("  The fix auto-falls back to normal mode for them.")
print()

fallback_count = 0
for sem_num in all_sems:
    primary = me.expected_batch_for_semester(sem_num)
    batches = db.get_qualified_batches(sem_num, primary)
    if not batches:
        batches = sorted({s["batch"] for s in all_students if s.get("batch")})
    label  = me.sem_display_label(sem_num)
    sem_db = str(sem_num)
    for batch in batches:
        table = me.syllabus_for_batch(batch)
        for s in me.get_subjects(sem_num, table):
            cc = s["course_code"]
            try:
                n = len(db.get_marks_for_subject(cc, semester=sem_db, batch=batch, history_mode=False))
                h = len(db.get_marks_for_subject(cc, semester=sem_db, batch=batch, history_mode=True))
            except Exception:
                continue
            if h == 0 and n > 0:
                fallback_count += 1
                print(f"  {label:<20} batch={batch:<6} {cc:<12}  hist=0, normal={n}  -> fallback fires")

if fallback_count == 0:
    print("  (none - all subjects either have marks already or have no enrolled students)")

# ============================================================
# SECTION 5 - UNIQUE constraint integrity
# ============================================================
print()
print(SEP2)
print("  SECTION 5 - UNIQUE(student_id, course_code) integrity")
print(SEP2)

with sqlite3.connect(DB_PATH) as con:
    dups = con.execute("""
        SELECT student_id, course_code, COUNT(*) as n
        FROM internal_marks
        GROUP BY student_id, course_code
        HAVING n > 1
    """).fetchall()
    if dups:
        print(f"  FAIL: {len(dups)} duplicate (student_id, course_code) pairs found")
        for d in dups[:10]:
            print(f"    student={d[0]}  course={d[1]}  count={d[2]}")
        ISSUES.append(("---", "---", "---", f"Duplicate (student_id, course_code): {len(dups)} pairs"))
    else:
        print("  OK  No duplicates - UNIQUE constraint is clean")

with sqlite3.connect(DB_PATH) as con:
    null_rows = con.execute("""
        SELECT m.student_id, m.course_code, s.batch
        FROM internal_marks m
        JOIN students s ON m.student_id = s.student_id
        WHERE m.semester IS NULL
        LIMIT 15
    """).fetchall()
    if null_rows:
        print(f"\n  WARN: {len(null_rows)} mark rows still have NULL semester (showing up to 15):")
        for r in null_rows:
            print(f"    student={r[0]}  course={r[1]}  batch={r[2]}")
        ISSUES.append(("---", "---", "---", f"Mark rows with NULL semester may cause history-mode misses"))
    else:
        print("  OK  All mark rows have a non-NULL semester value")

# ============================================================
# SECTION 6 - Syllabus coverage per batch
# ============================================================
print()
print(SEP2)
print("  SECTION 6 - Syllabus coverage per batch")
print(SEP2)

distinct_batches = sorted(
    {s["batch"] for s in all_students if s.get("batch")},
    key=lambda b: int(b) if b.isdigit() else 0,
    reverse=True,
)
for batch in distinct_batches:
    table = me.syllabus_for_batch(batch)
    total = sum(len(me.get_subjects(sn, table)) for sn in all_sems)
    print(f"  Batch {batch:<6} -> {table:<14}  {total} subjects across all sems")

# ============================================================
# SECTION 7 - Cross-batch subject overlap (same code, different semesters)
# ============================================================
print()
print(SEP2)
print("  SECTION 7 - Course codes that appear in both old & new syllabus")
print(SEP2)

import sqlite3 as _sql
from config import DATA_DIR
subjects_db = os.path.join(DATA_DIR, "subjects.db")
if os.path.exists(subjects_db):
    with _sql.connect(subjects_db) as sc:
        sc.row_factory = _sql.Row
        try:
            new_codes = {r[0]: r[1] for r in sc.execute(
                "SELECT course_code, semester FROM new_syllabus").fetchall()}
            old_codes = {r[0]: r[1] for r in sc.execute(
                "SELECT course_code, semester FROM old_syllabus").fetchall()}
        except Exception as exc:
            print(f"  Could not read subjects.db: {exc}")
            new_codes = old_codes = {}

    overlap = set(new_codes) & set(old_codes)
    different_sem = [(cc, old_codes[cc], new_codes[cc])
                     for cc in overlap if old_codes[cc] != new_codes[cc]]
    same_sem = [cc for cc in overlap if old_codes[cc] == new_codes[cc]]

    print(f"  Shared codes (same sem in both syllabi):      {len(same_sem)}")
    if different_sem:
        print(f"  Shared codes with DIFFERENT semesters:       {len(different_sem)}  <- IMPORTANT")
        for cc, o, n in different_sem:
            print(f"    {cc:<12}  old_sem={o}  new_sem={n}")
            ISSUES.append(("---", "---", cc,
                           f"Same course code, different semester in old ({o}) vs new ({n}) syllabus"))
    else:
        print("  OK  No shared codes differ in semester number")
else:
    print("  subjects.db not found - skipping")

# ============================================================
# ISSUE SUMMARY
# ============================================================
print()
print(SEP2)
print("  ISSUE SUMMARY")
print(SEP2)
if ISSUES:
    for sem_lbl, batch, cc, msg in ISSUES:
        tag = f"[{sem_lbl}]" if sem_lbl != "---" else "[general]"
        print(f"  {tag}  batch={batch}  {cc}  ->  {msg}")
else:
    print("  No issues detected across all tested combinations.")

print()
print(SEP2)
print("  DONE")
print(SEP2)
