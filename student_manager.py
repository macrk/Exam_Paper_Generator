"""
student_manager.py - High-level student operations (facade over database.py)
"""
from typing import List, Dict, Optional, Any, Tuple
import database as db


def get_all() -> List[Dict]:
    return db.get_all_students()


def search(query: str) -> List[Dict]:
    return db.search_students(query.strip())


def filter_by(faculty="", program="", semester="", batch="") -> List[Dict]:
    return db.filter_students(faculty, program, semester, batch)


def search_and_filter(query="", faculty="", program="", semester="", batch="") -> List[Dict]:
    return db.search_and_filter_students(query, faculty, program, semester, batch)


def get_one(student_id: str) -> Optional[Dict]:
    return db.get_student(student_id)


def add(data: Dict[str, Any]) -> Tuple[bool, str]:
    if not str(data.get("student_id", "")).strip():
        return False, "Student ID is required."
    if not str(data.get("name", "")).strip():
        return False, "Name is required."
    ok = db.add_student(data)
    if ok:
        return True, "Student added successfully."
    return False, f"Student ID '{data['student_id']}' already exists."


def update(original_id: str, data: Dict[str, Any]) -> Tuple[bool, str]:
    if not str(data.get("student_id", "")).strip():
        return False, "Student ID is required."
    if not str(data.get("name", "")).strip():
        return False, "Name is required."
    ok = db.update_student(original_id, data)
    if ok:
        return True, "Student updated successfully."
    return False, f"Student ID '{data['student_id']}' already taken by another record."


def delete(student_id: str) -> Tuple[bool, str]:
    ok = db.delete_student(student_id)
    if ok:
        return True, f"Student '{student_id}' deleted."
    return False, f"Student '{student_id}' not found."


def distinct_values(column: str) -> List[str]:
    return db.get_distinct_values(column)


def total_count() -> int:
    return db.get_student_count()
