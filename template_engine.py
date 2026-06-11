"""
template_engine.py - DOCX template rendering with placeholder replacement
"""
import os
import re
import logging
from typing import Dict, Any, List, Tuple
from docxtpl import DocxTemplate
from config import TEMPLATE_DIR, OUTPUT_STUDENTS_DIR as OUTPUT_DIR

logger = logging.getLogger(__name__)

PLACEHOLDER_RE = re.compile(r"\{\{(\w+)\}\}")


def list_templates() -> List[str]:
    if not os.path.isdir(TEMPLATE_DIR):
        return []
    return sorted(
        f for f in os.listdir(TEMPLATE_DIR)
        if f.lower().endswith(".docx")
    )


def get_template_placeholders(template_name: str) -> List[str]:
    path = os.path.join(TEMPLATE_DIR, template_name)
    try:
        tpl = DocxTemplate(path)
        return sorted(tpl.get_undeclared_template_variables())
    except Exception as exc:
        logger.warning("Could not read placeholders from %s: %s", template_name, exc)
        return []


def _safe_filename(value: str) -> str:
    return re.sub(r'[^\w\s\-]', '', value).strip().replace(" ", "_")


def generate_document(
    template_name: str,
    student_data: Dict[str, Any],
    output_name: str = "",
) -> Tuple[bool, str]:
    template_path = os.path.join(TEMPLATE_DIR, template_name)
    if not os.path.isfile(template_path):
        return False, f"Template not found: {template_name}"

    try:
        tpl = DocxTemplate(template_path)
        context = {k: (str(v) if v is not None else "") for k, v in student_data.items()}
        tpl.render(context)

        if not output_name:
            base = os.path.splitext(template_name)[0]
            sname = _safe_filename(student_data.get("name", "unknown"))
            sid   = _safe_filename(str(student_data.get("student_id", "")))
            output_name = f"{base}_{sname}_{sid}.docx"

        os.makedirs(OUTPUT_DIR, exist_ok=True)
        out_path = os.path.join(OUTPUT_DIR, output_name)
        tpl.save(out_path)
        logger.info("Generated: %s", out_path)
        return True, out_path
    except Exception as exc:
        logger.error("Generation failed for %s: %s", template_name, exc)
        return False, str(exc)


def generate_bulk(
    template_name: str,
    students: List[Dict[str, Any]],
    progress_callback=None,
) -> List[Tuple[str, bool, str]]:
    results = []
    total = len(students)
    for idx, student in enumerate(students, 1):
        ok, path_or_err = generate_document(template_name, student)
        results.append((student.get("name", "?"), ok, path_or_err))
        if progress_callback:
            progress_callback(idx, total)
    return results
