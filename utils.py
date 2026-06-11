"""
utils.py - Shared utility helpers
"""
import os
import sys
import logging
import subprocess
import platform
from datetime import datetime


def setup_logging(level=logging.INFO) -> None:
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )


def open_folder(path: str) -> None:
    """Open a folder in the OS file manager."""
    path = os.path.abspath(path)
    try:
        if platform.system() == "Windows":
            os.startfile(path)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


def open_file(path: str) -> None:
    """Open a file with the default application."""
    path = os.path.abspath(path)
    try:
        if platform.system() == "Windows":
            os.startfile(path)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


def format_date(value: str) -> str:
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(str(value), fmt).strftime("%B %d, %Y")
        except ValueError:
            continue
    return str(value)


def truncate(text: str, max_len: int = 40) -> str:
    return text if len(text) <= max_len else text[:max_len - 1] + "…"


def clean_phone(val: str) -> str:
    """Normalize phone number — strip float .0 suffix Excel writes (e.g. '9841234567.0' → '9841234567')."""
    val = str(val).strip()
    if not val:
        return val
    if "." in val:
        try:
            f = float(val)
            if f == int(f) and f >= 0:
                return str(int(f))
        except (ValueError, OverflowError):
            pass
    return val
