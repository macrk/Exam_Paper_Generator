#!/usr/bin/env python3
"""
main.py - Entry point for Student Document Automation System
"""
import sys
import logging
from utils import setup_logging

setup_logging(logging.INFO)

if __name__ == "__main__":
    try:
        from gui import App
        app = App()
        app.mainloop()
    except ImportError as exc:
        print(f"Missing dependency: {exc}")
        print("Run:  pip install -r requirements.txt")
        sys.exit(1)
