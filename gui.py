"""
gui.py - Main application GUI built with CustomTkinter
"""
import logging
import os
import shutil
import threading
import tkinter as tk
from datetime import datetime
from tkinter import ttk, filedialog, messagebox
from typing import List, Dict, Optional, Any
import customtkinter as ctk

logger = logging.getLogger(__name__)

import attendance_engine as ae
import database as db
import excel_import as ei
import student_manager as sm
import marks_engine as me
import marks_import as mi
import exam_sheet_engine as ese
import generate_engine as ge
from config import *
from utils import open_folder, open_file, truncate


ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


# ─────────────────────────── Reusable Widgets ──────────────────────────────

class IconButton(ctk.CTkButton):
    def __init__(self, master, text="", icon="", **kw):
        kw.setdefault("font", FONT_BODY)
        super().__init__(
            master,
            text=f"{icon}  {text}" if icon else text,
            corner_radius=8,
            **kw,
        )


class SectionTitle(ctk.CTkLabel):
    def __init__(self, master, text, **kw):
        super().__init__(master, text=text, font=FONT_HEADING,
                         text_color=COLOR_TEXT, **kw)


class CardFrame(ctk.CTkFrame):
    def __init__(self, master, **kw):
        kw.setdefault("fg_color", COLOR_CARD)
        kw.setdefault("corner_radius", 12)
        super().__init__(master, **kw)


class Separator(ctk.CTkFrame):
    def __init__(self, master, **kw):
        super().__init__(master, height=1, fg_color=COLOR_BORDER, **kw)


class NotificationBar(ctk.CTkFrame):
    def __init__(self, master, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._label = ctk.CTkLabel(self, text="", font=FONT_BODY,
                                   text_color=COLOR_TEXT, anchor="w",
                                   wraplength=900)
        self._label.pack(fill="x", padx=12, pady=4)
        self._after_id = None

    def show(self, msg: str, kind: str = "info", duration: int = 5000) -> None:
        colors = {"info": COLOR_ACCENT, "success": COLOR_ACCENT2,
                  "warning": COLOR_WARNING, "error": COLOR_DANGER}
        color = colors.get(kind, COLOR_ACCENT)
        self.configure(fg_color=color)
        self._label.configure(text=msg, text_color="white")
        if self._after_id:
            self.after_cancel(self._after_id)
        self._after_id = self.after(duration, self.clear)

    def clear(self) -> None:
        self.configure(fg_color="transparent")
        self._label.configure(text="")


# ─────────────────────────── Student Form Dialog ───────────────────────────

class StudentFormDialog(ctk.CTkToplevel):
    def __init__(self, master, title="Add Student", data: Optional[Dict] = None):
        super().__init__(master)
        self.title(title)
        self.geometry("520x620")
        self.resizable(False, False)
        self.grab_set()
        self.result: Optional[Dict] = None

        self.configure(fg_color=COLOR_BG)
        ctk.CTkLabel(self, text=title, font=FONT_HEADING,
                     text_color=COLOR_TEXT).pack(pady=(20, 10))
        Separator(self).pack(fill="x", padx=20)

        form = CardFrame(self)
        form.pack(fill="both", expand=True, padx=20, pady=10)

        self._entries: Dict[str, Any] = {}
        _sem_labels = [me.sem_display_label(n) for n in range(1, 9)]
        for idx, field in enumerate(STUDENT_FIELDS):
            label = FIELD_LABELS.get(field, field)
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=idx, column=0, padx=(16, 8), pady=5, sticky="w")
            if field == "semester":
                current = ""
                if data:
                    raw = str(data.get("semester", "") or "")
                    try:
                        current = me.sem_display_label(int(raw))
                    except (ValueError, TypeError):
                        current = _sem_labels[0]
                var = ctk.StringVar(value=current or _sem_labels[0])
                w = ctk.CTkComboBox(
                    form, variable=var, values=_sem_labels,
                    width=280, font=FONT_BODY,
                    fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
                    dropdown_fg_color=COLOR_CARD,
                )
                w.grid(row=idx, column=1, padx=(0, 16), pady=5, sticky="ew")
                self._entries[field] = w
            else:
                ent = ctk.CTkEntry(form, width=280, font=FONT_BODY,
                                   fg_color=COLOR_ENTRY_BG,
                                   border_color=COLOR_BORDER)
                ent.grid(row=idx, column=1, padx=(0, 16), pady=5, sticky="ew")
                if data:
                    ent.insert(0, str(data.get(field, "") or ""))
                self._entries[field] = ent

        form.grid_columnconfigure(1, weight=1)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=14)
        IconButton(btn_row, text="Cancel", icon="✕",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   command=self.destroy, width=110).pack(side="left", padx=8)
        IconButton(btn_row, text="Save", icon="✓",
                   fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                   command=self._save, width=110).pack(side="left", padx=8)

    def _save(self) -> None:
        self.result = {f: self._entries[f].get().strip() for f in STUDENT_FIELDS}
        self.destroy()


# ─────────────────────────── Exam Sheet Dialog ─────────────────────────────

class ExamSheetDialog(ctk.CTkToplevel):
    """Dialog to collect details for generating a Mid-term / Pre-Board exam sheet."""

    def __init__(self, master, semester_text: str = "", program: str = "",
                 subject_label: str = "", course_code: str = ""):
        super().__init__(master)
        self.title("Generate Exam Sheet")
        self.geometry("480x400")
        self.resizable(False, False)
        self.grab_set()
        self.result: Optional[Dict] = None

        self.configure(fg_color=COLOR_BG)
        ctk.CTkLabel(self, text="Exam Sheet Details", font=FONT_HEADING,
                     text_color=COLOR_TEXT).pack(pady=(20, 8))
        Separator(self).pack(fill="x", padx=20)

        form = CardFrame(self)
        form.pack(fill="both", expand=True, padx=20, pady=10)
        form.grid_columnconfigure(1, weight=1)

        fields = [
            ("Exam Type",     "_exam_type",     "combo",  ese.EXAM_TYPES),
            ("Full Marks",    "_full_marks",     "entry",  "100"),
            ("Date of Exam",  "_date_of_exam",   "entry",  ""),
            ("Academic Year", "_academic_year",  "entry",  str(NEPALI_YEAR)),
            ("Semester",      "_semester",       "entry",  semester_text),
            ("Program",       "_program",        "entry",  program),
        ]

        self._widgets: Dict[str, Any] = {}
        for idx, (label, attr, wtype, default) in enumerate(fields):
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=idx, column=0, padx=(16, 8), pady=6, sticky="w")
            if wtype == "combo":
                var = ctk.StringVar(value=default[0] if default else "")
                w = ctk.CTkComboBox(form, variable=var, values=default,
                                    width=260, font=FONT_BODY,
                                    fg_color=COLOR_ENTRY_BG,
                                    button_color=COLOR_ACCENT,
                                    dropdown_fg_color=COLOR_CARD)
                w.grid(row=idx, column=1, padx=(0, 16), pady=6, sticky="ew")
                self._widgets[attr] = var
            else:
                ent = ctk.CTkEntry(form, width=260, font=FONT_BODY,
                                   fg_color=COLOR_ENTRY_BG,
                                   border_color=COLOR_BORDER)
                ent.insert(0, str(default))
                ent.grid(row=idx, column=1, padx=(0, 16), pady=6, sticky="ew")
                self._widgets[attr] = ent

        self._subject_label  = subject_label
        self._course_code    = course_code

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=12)
        IconButton(btn_row, text="Cancel", icon="✕",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   command=self.destroy, width=110).pack(side="left", padx=8)
        IconButton(btn_row, text="Generate", icon="🖨",
                   fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                   command=self._save, width=130).pack(side="left", padx=8)

    def _get(self, attr: str) -> str:
        w = self._widgets[attr]
        if isinstance(w, ctk.StringVar):
            return w.get().strip()
        return w.get().strip()

    def _save(self) -> None:
        try:
            fm = int(self._get("_full_marks"))
            if fm <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Input",
                                 "Full Marks must be a positive integer.",
                                 parent=self)
            return
        if not self._get("_date_of_exam"):
            messagebox.showerror("Invalid Input",
                                 "Date of Exam cannot be empty.",
                                 parent=self)
            return
        self.result = {
            "exam_type":     self._get("_exam_type"),
            "full_marks":    fm,
            "date_of_exam":  self._get("_date_of_exam"),
            "academic_year": self._get("_academic_year"),
            "semester_text": self._get("_semester"),
            "program":       self._get("_program"),
            "subject_label": self._subject_label,
            "course_code":   self._course_code,
        }
        self.destroy()


# ─────────────────────────── Viva Export Dialog ────────────────────────────

class VivaExportDialog(ctk.CTkToplevel):
    """Collects Internal Subject Teacher and Subject Expert names before exporting the viva sheet."""

    def __init__(self, master, subject_name: str = "", course_code: str = ""):
        super().__init__(master)
        self.title("Export Practical Assessment Sheet")
        self.geometry("480x260")
        self.resizable(False, False)
        self.grab_set()
        self.result: Optional[Dict] = None

        self.configure(fg_color=COLOR_BG)
        ctk.CTkLabel(self, text="Practical Assessment Sheet",
                     font=FONT_HEADING, text_color=COLOR_TEXT).pack(pady=(20, 4))
        ctk.CTkLabel(self, text=f"{course_code}  –  {subject_name}",
                     font=FONT_SMALL, text_color=COLOR_SUBTEXT).pack(pady=(0, 8))
        Separator(self).pack(fill="x", padx=20)

        form = CardFrame(self)
        form.pack(fill="both", expand=True, padx=20, pady=10)
        form.grid_columnconfigure(1, weight=1)

        self._widgets: Dict[str, ctk.CTkEntry] = {}
        for idx, (label, attr) in enumerate([
            ("Internal Teacher Name", "_teacher"),
            ("Subject Expert Name",   "_expert"),
        ]):
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=idx, column=0, padx=(16, 8), pady=10, sticky="w")
            ent = ctk.CTkEntry(form, width=250, font=FONT_BODY,
                               fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER)
            ent.grid(row=idx, column=1, padx=(0, 16), pady=10, sticky="ew")
            self._widgets[attr] = ent

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=12)
        IconButton(btn_row, text="Cancel", icon="✕",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   command=self.destroy, width=110).pack(side="left", padx=8)
        IconButton(btn_row, text="Export", icon="📤",
                   fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                   command=self._save, width=110).pack(side="left", padx=8)

    def _save(self) -> None:
        self.result = {
            "teacher_name": self._widgets["_teacher"].get().strip(),
            "expert_name":  self._widgets["_expert"].get().strip(),
        }
        self.destroy()


# ─────────────────────────── Student Table ─────────────────────────────────

class StudentTable(ctk.CTkFrame):
    COLS = [
        ("student_id", "Student ID", 110),
        ("name",       "Full Name",  180),
        ("faculty",    "Faculty",    130),
        ("program",    "Program",    150),
        ("semester",   "Semester",    80),
        ("batch",      "Batch",       80),
        ("phone",      "Phone",      120),
        ("email",      "Email",      190),
    ]

    def __init__(self, master, on_select=None, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._on_select = on_select
        self._build()

    def _build(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Custom.Treeview",
                        background=COLOR_ROW_ODD,
                        foreground=COLOR_TEXT,
                        fieldbackground=COLOR_ROW_ODD,
                        rowheight=30,
                        font=FONT_BODY,
                        borderwidth=0)
        style.configure("Custom.Treeview.Heading",
                        background=COLOR_SIDEBAR,
                        foreground=COLOR_SUBTEXT,
                        font=("Segoe UI", 10, "bold"),
                        relief="flat")
        style.map("Custom.Treeview",
                  background=[("selected", COLOR_ROW_SEL)],
                  foreground=[("selected", "white")])
        style.map("Custom.Treeview.Heading",
                  background=[("active", COLOR_HOVER)])

        cols = [c[0] for c in self.COLS]
        self._tree = ttk.Treeview(self, columns=cols, show="headings",
                                  style="Custom.Treeview",
                                  selectmode="extended")
        for cid, label, width in self.COLS:
            self._tree.heading(cid, text=label,
                               command=lambda c=cid: self._sort(c, False))
            self._tree.column(cid, width=width, minwidth=60, anchor="w")

        vsb = ttk.Scrollbar(self, orient="vertical",
                            command=self._tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal",
                            command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._tree.bind("<<TreeviewSelect>>", self._selection_changed)
        self._tree.tag_configure("odd",  background=COLOR_ROW_ODD)
        self._tree.tag_configure("even", background=COLOR_ROW_EVEN)

    def _sort(self, col: str, reverse: bool) -> None:
        data = [(self._tree.set(k, col), k) for k in self._tree.get_children()]
        data.sort(reverse=reverse)
        for i, (_, k) in enumerate(data):
            self._tree.move(k, "", i)
        self._tree.heading(col, command=lambda: self._sort(col, not reverse))

    def load(self, students: List[Dict]) -> None:
        self._tree.delete(*self._tree.get_children())
        for i, s in enumerate(students):
            tag = "odd" if i % 2 else "even"
            values = []
            for cid, _, _ in self.COLS:
                v = s.get(cid, "")
                if cid == "semester":
                    try:
                        v = me.sem_display_label(int(v))
                    except (ValueError, TypeError):
                        pass
                values.append(v)
            self._tree.insert("", "end", iid=str(s["student_id"]),
                              values=values, tags=(tag,))

    def _selection_changed(self, _event=None) -> None:
        if self._on_select:
            self._on_select(self.selected_ids())

    def selected_ids(self) -> List[str]:
        return list(self._tree.selection())

    def select_all(self) -> None:
        self._tree.selection_set(self._tree.get_children())

    def deselect_all(self) -> None:
        self._tree.selection_remove(self._tree.get_children())


# ─────────────────────────── Panels ────────────────────────────────────────

class DashboardPanel(ctk.CTkFrame):
    def __init__(self, master, app, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._att_data: Dict[int, Dict] = {}
        self._att_sem: Optional[int] = None
        self._att_threshold: float = 80.0
        self._build()

    def _build(self) -> None:
        SectionTitle(self, "Dashboard").pack(anchor="w", padx=4, pady=(0, 8))
        self._build_attendance_section()

    # ── Students Attendance dashboard ─────────────────────────────────────

    def _build_attendance_section(self) -> None:
        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(fill="x", pady=(18, 6))
        ctk.CTkLabel(hdr, text="Students Attendance", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).pack(side="left", padx=4)

        self._att_sem_btn = ctk.CTkSegmentedButton(
            hdr, values=["—"], command=self._on_att_sem,
            font=FONT_BODY, height=28,
            selected_color=COLOR_ACCENT, selected_hover_color="#3a75e0",
            unselected_color=COLOR_CARD, unselected_hover_color=COLOR_HOVER,
        )
        self._att_sem_btn.pack(side="left", padx=14)

        IconButton(hdr, text="Import Attendance", icon="📥",
                   fg_color=COLOR_ACCENT2, hover_color="#2db38a",
                   width=170, height=30,
                   command=self._import_attendance).pack(side="left", padx=4)

        self._att_updated_lbl = ctk.CTkLabel(hdr, text="", font=FONT_SMALL,
                                             text_color=COLOR_SUBTEXT)
        self._att_updated_lbl.pack(side="right", padx=4)

        self._att_thresh_var = ctk.StringVar(value="80")
        ctk.CTkEntry(hdr, textvariable=self._att_thresh_var,
                     width=48, height=26, font=FONT_BODY,
                     fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER,
                     justify="center").pack(side="right", padx=(2, 14))
        ctk.CTkLabel(hdr, text="Threshold %", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="right", padx=2)
        self._att_thresh_var.trace_add("write", self._on_att_threshold)

        card = CardFrame(self)
        card.pack(fill="both", expand=True)
        card.grid_columnconfigure(0, weight=2, uniform="att")
        card.grid_columnconfigure(1, weight=3, uniform="att")
        card.grid_rowconfigure(2, weight=1)

        # Overview strip (spans both columns)
        self._att_overview = ctk.CTkFrame(card, fg_color="transparent")
        self._att_overview.grid(row=0, column=0, columnspan=2, sticky="ew",
                                padx=12, pady=(12, 4))

        ctk.CTkLabel(card, text="Subject-wise average", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT, anchor="w").grid(
            row=1, column=0, sticky="w", padx=(18, 6), pady=(6, 0))
        self._att_low_title = ctk.CTkLabel(card, text="Low attendance",
                                           font=FONT_SMALL,
                                           text_color=COLOR_SUBTEXT, anchor="w")
        self._att_low_title.grid(row=1, column=1, sticky="w", padx=(12, 18), pady=(6, 0))

        self._att_subj_frame = ctk.CTkScrollableFrame(
            card, fg_color="transparent",
            scrollbar_button_color=COLOR_BORDER,
            scrollbar_button_hover_color=COLOR_HOVER,
        )
        self._att_subj_frame.grid(row=2, column=0, sticky="nsew",
                                  padx=(12, 6), pady=(2, 12))

        self._att_low_frame = ctk.CTkFrame(card, fg_color="transparent")
        self._att_low_frame.grid(row=2, column=1, sticky="nsew",
                                 padx=(6, 12), pady=(2, 12))

        style = ttk.Style()
        style.configure("Att.Treeview",
                        background=COLOR_ROW_ODD, foreground=COLOR_TEXT,
                        fieldbackground=COLOR_ROW_ODD, rowheight=26,
                        font=FONT_SMALL, borderwidth=0)
        style.configure("Att.Treeview.Heading",
                        background=COLOR_SIDEBAR, foreground=COLOR_SUBTEXT,
                        font=("Segoe UI", 9, "bold"), relief="flat")
        style.map("Att.Treeview",
                  background=[("selected", COLOR_ROW_SEL)],
                  foreground=[("selected", "white")])

    def _import_attendance(self) -> None:
        """Copy daily attendance export(s) into the data folder and reload."""
        paths = filedialog.askopenfilenames(
            title="Select Attendance Export(s)",
            filetypes=[("Attendance exports", "*.xls"), ("All files", "*.*")],
        )
        if not paths:
            return
        imported, errors = [], []
        for src in paths:
            fn = os.path.basename(src)
            if not fn.lower().endswith("_atten.xls"):
                errors.append(f"{fn}: name must end with '_Atten.xls' "
                              f"(e.g. BCA_2nd_Atten.xls)")
                continue
            if ae._SEM_RE.search(fn) is None:
                errors.append(f"{fn}: cannot infer semester from name — "
                              f"rename like 'BCA_2nd_Atten.xls'")
                continue
            try:
                ae.load_semester(src)   # validate layout before copying
            except Exception as exc:
                errors.append(f"{fn}: not a valid attendance export ({exc})")
                continue
            try:
                shutil.copy2(src, os.path.join(DATA_DIR, fn))
                imported.append(fn)
            except Exception as exc:
                errors.append(f"{fn}: copy failed ({exc})")

        if imported:
            self.refresh()
        if errors:
            kind = "warning" if imported else "error"
            self._app.notify(
                f"Imported {len(imported)} file(s). {errors[0]}", kind)
        else:
            self._app.notify(
                f"Imported {len(imported)} attendance file(s): "
                f"{', '.join(imported)}", "success")

    def _on_att_sem(self, value: str) -> None:
        try:
            self._att_sem = int(str(value).split()[-1])
        except (ValueError, IndexError):
            return
        self._render_attendance()

    def _on_att_threshold(self, *_args) -> None:
        try:
            thr = float(self._att_thresh_var.get())
        except ValueError:
            return
        if 0 <= thr <= 100:
            self._att_threshold = thr
            self._render_attendance()

    def _refresh_attendance(self) -> None:
        self._att_data = ae.load_all()
        sems = sorted(self._att_data.keys())
        if not sems:
            self._att_sem = None
            self._att_sem_btn.configure(values=["—"])
            self._att_updated_lbl.configure(
                text="No attendance files (*_Atten.xls) found in data folder.")
            for holder in (self._att_overview, self._att_subj_frame,
                           self._att_low_frame):
                for w in holder.winfo_children():
                    w.destroy()
            self._att_low_title.configure(text="Low attendance")
            return
        labels = [f"Sem {n}" for n in sems]
        self._att_sem_btn.configure(values=labels)
        if self._att_sem not in self._att_data:
            self._att_sem = sems[0]
        self._att_sem_btn.set(f"Sem {self._att_sem}")
        self._render_attendance()

    @staticmethod
    def _att_pct_color(pct: Optional[float], thr: float) -> str:
        if pct is None:
            return COLOR_SUBTEXT
        if pct >= thr:
            return COLOR_ACCENT2
        if pct >= thr - 15:
            return COLOR_WARNING
        return COLOR_DANGER

    def _render_attendance(self) -> None:
        data = self._att_data.get(self._att_sem)
        if not data:
            return
        thr      = self._att_threshold
        students = data["students"]
        subjects = data["subjects"]

        pcts = [s["pct"] for s in students if s["pct"] is not None]
        avg  = round(sum(pcts) / len(pcts), 1) if pcts else 0.0
        low  = [s for s in students if s["pct"] is not None and s["pct"] < thr]

        updated = datetime.fromtimestamp(data["mtime"]).strftime("%Y-%m-%d %H:%M")
        self._att_updated_lbl.configure(
            text=f"Last class: {data['last_date']} (B.S.)  ·  file updated {updated}")

        # ── Overview cards ────────────────────────────────────────────────
        for w in self._att_overview.winfo_children():
            w.destroy()
        cards = [
            ("Average attendance", f"{avg}%", self._att_pct_color(avg, thr)),
            ("Students",           str(len(students)), COLOR_ACCENT),
            (f"Below {thr:g}%",    str(len(low)),
             COLOR_DANGER if low else COLOR_ACCENT2),
            ("Class days",         str(data["class_days"]), COLOR_ACCENT),
            ("Subjects",           str(len(subjects)), COLOR_ACCENT),
        ]
        for i, (label, value, color) in enumerate(cards):
            cell = ctk.CTkFrame(self._att_overview, fg_color=COLOR_ENTRY_BG,
                                corner_radius=8)
            cell.grid(row=0, column=i, padx=4, sticky="ew")
            self._att_overview.grid_columnconfigure(i, weight=1)
            ctk.CTkLabel(cell, text=value, font=("Segoe UI", 17, "bold"),
                         text_color=color).pack(pady=(7, 0))
            ctk.CTkLabel(cell, text=label, font=FONT_SMALL,
                         text_color=COLOR_SUBTEXT).pack(pady=(0, 7))

        # ── Subject-wise breakdown ────────────────────────────────────────
        for w in self._att_subj_frame.winfo_children():
            w.destroy()
        for srow in subjects:
            pct   = srow["pct"]
            color = self._att_pct_color(pct, thr)
            block = ctk.CTkFrame(self._att_subj_frame, fg_color="transparent")
            block.pack(fill="x", pady=(2, 6))
            top = ctk.CTkFrame(block, fg_color="transparent")
            top.pack(fill="x")
            ctk.CTkLabel(top, text=truncate(srow["subject"], 34), font=FONT_BODY,
                         text_color=COLOR_TEXT, anchor="w").pack(side="left")
            ctk.CTkLabel(top, text=f"{pct:g}%" if pct is not None else "—",
                         font=("Segoe UI", 11, "bold"),
                         text_color=color).pack(side="right")
            bar = ctk.CTkProgressBar(block, height=8, corner_radius=4,
                                     fg_color=COLOR_ENTRY_BG,
                                     progress_color=color)
            bar.pack(fill="x", pady=(2, 0))
            bar.set((pct or 0) / 100.0)
            ctk.CTkLabel(block,
                         text=f"{srow['present']} present / {srow['held']} marked"
                              f"  ·  {srow['days']} class day(s)",
                         font=FONT_SMALL, text_color=COLOR_SUBTEXT,
                         anchor="w").pack(fill="x")

        # ── Low-attendance student list ───────────────────────────────────
        self._att_low_title.configure(
            text=f"Low attendance — {len(low)} of {len(students)} "
                 f"student(s) below {thr:g}%")
        for w in self._att_low_frame.winfo_children():
            w.destroy()
        if not low:
            ctk.CTkLabel(self._att_low_frame,
                         text=f"🎉  No students below {thr:g}%.",
                         font=FONT_BODY, text_color=COLOR_ACCENT2).pack(pady=24)
            return

        subj_names = [s["subject"] for s in subjects]
        cols = ["name", "sid", "overall"] + [f"s{i}" for i in range(len(subj_names))]
        tree = ttk.Treeview(self._att_low_frame, columns=cols, show="headings",
                            style="Att.Treeview", selectmode="none")
        tree.heading("name", text="Student")
        tree.column("name", width=160, minwidth=120, anchor="w")
        tree.heading("sid", text="ID")
        tree.column("sid", width=70, minwidth=60, anchor="w")
        tree.heading("overall", text="Overall")
        tree.column("overall", width=64, minwidth=56, anchor="center")
        for i, sname in enumerate(subj_names):
            tree.heading(f"s{i}", text=truncate(sname, 14))
            tree.column(f"s{i}", width=84, minwidth=60, anchor="center")

        def fmt(p):
            return f"{p:g}%" if p is not None else "—"

        for s in low:
            per_subj = [fmt(s["subjects"].get(n)) for n in subj_names]
            tag = "crit" if s["pct"] < thr - 15 else "warn"
            tree.insert("", "end",
                        values=[s["name"], s["school_id"], fmt(s["pct"]), *per_subj],
                        tags=(tag,))
        tree.tag_configure("crit", foreground=COLOR_DANGER)
        tree.tag_configure("warn", foreground=COLOR_WARNING)

        vsb = ttk.Scrollbar(self._att_low_frame, orient="vertical",
                            command=tree.yview)
        hsb = ttk.Scrollbar(self._att_low_frame, orient="horizontal",
                            command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self._att_low_frame.grid_rowconfigure(0, weight=1)
        self._att_low_frame.grid_columnconfigure(0, weight=1)

    def refresh(self) -> None:
        try:
            self._refresh_attendance()
        except Exception:
            logger.exception("Attendance dashboard refresh failed")


class StudentsPanel(ctk.CTkFrame):
    def __init__(self, master, app, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._current_students: List[Dict] = []
        self._active_filter: Dict = {}
        self._sem_display_to_db: Dict[str, str] = {}
        self._build()

    # ── ghost/outlined button helper ──────────────────────────────────────
    @staticmethod
    def _ghost_btn(parent, text, color, cmd, width=88, height=32):
        return ctk.CTkButton(
            parent, text=text,
            font=FONT_BODY, width=width, height=height,
            fg_color="transparent", text_color=color,
            hover_color=COLOR_HOVER,
            border_width=1, border_color=color,
            corner_radius=8, command=cmd,
        )

    def _build(self) -> None:
        # ─── Header ───────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(fill="x", pady=(0, 8))
        SectionTitle(hdr, "Student Management").pack(side="left")

        # Count badge (pill)
        badge = ctk.CTkFrame(hdr, fg_color=COLOR_ACCENT, corner_radius=14)
        badge.pack(side="right")
        self._count_label = ctk.CTkLabel(
            badge, text="  0 students  ",
            font=("Segoe UI", 10, "bold"), text_color="white",
        )
        self._count_label.pack(padx=4, pady=3)

        # ─── Toolbar card ─────────────────────────────────────────────────
        tb = CardFrame(self)
        tb.pack(fill="x", pady=(0, 8))

        # Single row — record operations (Add / Edit / Delete / Refresh)
        # followed by data operations (Export / Template / Import)
        row1 = ctk.CTkFrame(tb, fg_color="transparent")
        row1.pack(fill="x", padx=14, pady=10)

        ctk.CTkLabel(row1, text="Records", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="left", padx=(0, 8))

        for text, color, cmd in [
            ("+ Add",     COLOR_ACCENT2, self._add),
            ("✎ Edit",    COLOR_ACCENT,  self._edit),
            ("✕ Delete",  COLOR_DANGER,  self._delete),
            ("↺ Refresh", COLOR_SUBTEXT, self.refresh),
        ]:
            self._ghost_btn(row1, text, color, cmd, width=90).pack(side="left", padx=3)

        ctk.CTkLabel(row1, text="Data", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="left", padx=(16, 8))

        for text, color, cmd, w in [
            ("↑ Export Filtered",   COLOR_ACCENT2, self._export_filtered,  140),
            ("↓ Download Template", COLOR_ACCENT,  self._export_template,  160),
            ("↥ Import Data",       COLOR_ACCENT2, self._import_data,      120),
        ]:
            self._ghost_btn(row1, text, color, cmd, width=w).pack(side="left", padx=3)

        # ─── Filter card ──────────────────────────────────────────────────
        fc = CardFrame(self)
        fc.pack(fill="x", pady=(0, 8))
        fc_row = ctk.CTkFrame(fc, fg_color="transparent")
        fc_row.pack(fill="x", padx=14, pady=10)

        # Search — grows to fill remaining width
        self._search_var = ctk.StringVar()
        s_wrap = ctk.CTkFrame(fc_row, fg_color="transparent")
        s_wrap.pack(side="left", fill="x", expand=True, padx=(0, 14))
        ctk.CTkLabel(s_wrap, text="Search", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(anchor="w", padx=2)
        ctk.CTkEntry(
            s_wrap, textvariable=self._search_var,
            placeholder_text="Name, ID, email, program, batch…",
            height=32, font=FONT_BODY,
            fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER,
        ).pack(fill="x")
        self._search_var.trace_add("write", lambda *_: self._do_search())

        # Dropdowns — label stacked above each combo
        for label, attr, w in [
            ("Faculty",  "_f_fac",   118),
            ("Program",  "_f_prog",  118),
            ("Semester", "_f_sem",   104),
            ("Batch",    "_f_bat",    88),
        ]:
            var = ctk.StringVar(value="All")
            setattr(self, attr + "_var", var)
            wrap = ctk.CTkFrame(fc_row, fg_color="transparent")
            wrap.pack(side="left", padx=(0, 8))
            ctk.CTkLabel(wrap, text=label, font=FONT_SMALL,
                         text_color=COLOR_SUBTEXT).pack(anchor="w", padx=2)
            cb = ctk.CTkComboBox(
                wrap, variable=var, values=["All"],
                width=w, height=32, font=FONT_BODY,
                fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
                dropdown_fg_color=COLOR_CARD,
                command=lambda *_: self._do_filter(),
            )
            cb.pack()
            setattr(self, attr, cb)

        # Clear button — aligned with the combos
        clr_wrap = ctk.CTkFrame(fc_row, fg_color="transparent")
        clr_wrap.pack(side="left", padx=(2, 0))
        ctk.CTkFrame(clr_wrap, height=15, fg_color="transparent").pack()  # spacer matches label height
        ctk.CTkButton(
            clr_wrap, text="✕  Clear",
            font=FONT_SMALL, width=74, height=32,
            fg_color="transparent", text_color=COLOR_SUBTEXT,
            hover_color=COLOR_HOVER,
            border_width=1, border_color=COLOR_BORDER,
            corner_radius=8, command=self._clear_filters,
        ).pack()

        # ─── Table ────────────────────────────────────────────────────────
        self._table = StudentTable(self, on_select=self._on_select)
        self._table.pack(fill="both", expand=True)

        # ─── Status bar ───────────────────────────────────────────────────
        sb = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=8)
        sb.pack(fill="x", pady=(6, 0))
        sb_inner = ctk.CTkFrame(sb, fg_color="transparent")
        sb_inner.pack(fill="x", padx=14, pady=5)
        self._status = ctk.CTkLabel(
            sb_inner, text="", font=FONT_SMALL,
            text_color=COLOR_SUBTEXT, anchor="w",
        )
        self._status.pack(side="left")
        self._sel_label = ctk.CTkLabel(
            sb_inner, text="", font=FONT_SMALL,
            text_color=COLOR_ACCENT, anchor="e",
        )
        self._sel_label.pack(side="right")

    def _update_counts(self, total: int, total_all: int = -1) -> None:
        badge_text = f"  {total} students  " if total_all < 0 or total == total_all \
            else f"  {total} / {total_all} students  "
        self._count_label.configure(text=badge_text)
        detail = f"{total} student(s)" if total_all < 0 or total == total_all \
            else f"Showing {total} of {total_all} student(s)"
        self._status.configure(text=detail)
        self._sel_label.configure(text="")

    def refresh(self) -> None:
        students = sm.get_all()
        self._current_students = students
        self._table.load(students)
        self._update_counts(len(students))
        self._refresh_filter_options()

    def _refresh_filter_options(self) -> None:
        for col, attr in [("faculty", "_f_fac"), ("program", "_f_prog"), ("batch", "_f_bat")]:
            vals = ["All"] + sm.distinct_values(col)
            getattr(self, attr).configure(values=vals)
        # Semester: show display labels, keep reverse map for DB query
        self._sem_display_to_db = {}
        sem_labels = ["All"]
        for s in sm.distinct_values("semester"):
            try:
                lbl = me.sem_display_label(int(s))
            except (ValueError, TypeError):
                lbl = s
            sem_labels.append(lbl)
            self._sem_display_to_db[lbl] = s
        self._f_sem.configure(values=sem_labels)

    def _apply_current_filters(self) -> None:
        q    = self._search_var.get().strip()
        fac  = self._f_fac_var.get()  if self._f_fac_var.get()  != "All" else ""
        prog = self._f_prog_var.get() if self._f_prog_var.get() != "All" else ""
        bat  = self._f_bat_var.get()  if self._f_bat_var.get()  != "All" else ""
        sem_disp = self._f_sem_var.get()
        if sem_disp in ("All", ""):
            sem = ""
        else:
            # Translate display label → canonical DB value.
            # If typed manually (not picked from dropdown), try to normalise via
            # database.normalize_semester so "Yr 2 – Sem 3" still fails gracefully.
            sem = self._sem_display_to_db.get(sem_disp)
            if sem is None:
                sem = db.normalize_semester(sem_disp)
        students = sm.search_and_filter(q, fac, prog, sem, bat)
        self._current_students = students
        self._table.load(students)
        total_all = sm.total_count()
        self._update_counts(len(students), total_all)

    def _do_search(self) -> None:
        self._apply_current_filters()

    def _do_filter(self) -> None:
        self._apply_current_filters()

    def _clear_filters(self) -> None:
        self._search_var.set("")
        for attr in ("_f_fac_var", "_f_prog_var", "_f_sem_var", "_f_bat_var"):
            getattr(self, attr).set("All")
        self.refresh()

    def _on_select(self, ids: List[str]) -> None:
        self._sel_label.configure(
            text=f"{len(ids)} selected" if ids else ""
        )

    def _add(self) -> None:
        dlg = StudentFormDialog(self, title="Add Student")
        self.wait_window(dlg)
        if dlg.result:
            ok, msg = sm.add(dlg.result)
            self._app.notify(msg, "success" if ok else "error")
            if ok:
                self.refresh()

    def _edit(self) -> None:
        ids = self._table.selected_ids()
        if not ids:
            self._app.notify("Select a student to edit.", "warning")
            return
        if len(ids) > 1:
            self._app.notify("Select only one student to edit.", "warning")
            return
        student = sm.get_one(ids[0])
        if not student:
            return
        dlg = StudentFormDialog(self, title="Edit Student", data=student)
        self.wait_window(dlg)
        if dlg.result:
            ok, msg = sm.update(ids[0], dlg.result)
            self._app.notify(msg, "success" if ok else "error")
            if ok:
                self.refresh()

    def _delete(self) -> None:
        ids = self._table.selected_ids()
        if not ids:
            self._app.notify("Select student(s) to delete.", "warning")
            return
        if not messagebox.askyesno(
            "Confirm Delete",
            f"Delete {len(ids)} student(s)? This cannot be undone."
        ):
            return
        for sid in ids:
            sm.delete(sid)
        self._app.notify(f"Deleted {len(ids)} student(s).", "success")
        self.refresh()

    def get_selected_students(self) -> List[Dict]:
        ids = self._table.selected_ids()
        return [s for s in self._current_students
                if str(s["student_id"]) in ids]

    def _export_filtered(self) -> None:
        if not self._current_students:
            self._app.notify("No students to export. Apply a filter or refresh first.", "warning")
            return
        sem = self._f_sem_var.get()
        if sem and sem != "All":
            safe = sem.strip().replace(" ", "_").replace("/", "-").replace("\\", "-")
            initial_name = f"students_{safe}.xlsx"
        else:
            initial_name = "students_filtered.xlsx"
        path = filedialog.asksaveasfilename(
            title="Export Filtered Students",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=initial_name,
        )
        if not path:
            return
        ok, msg = ei.export_students_excel(path, students=self._current_students)
        self._app.notify(msg, "success" if ok else "error")
        if ok:
            open_file(path)

    def _export_template(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save Student Template",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="students_template.xlsx",
        )
        if not path:
            return
        ok, msg = ei.export_students_excel(path)
        self._app.notify(msg, "success" if ok else "error")
        if ok:
            open_file(path)

    def _import_data(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Student Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        ok, msg, stats = ei.import_excel(path)
        self._app.notify(msg, "success" if ok else "error")
        if ok:
            self.refresh()
            self._app._panels["dashboard"].refresh()


# ─────────────────────── Internal Exam Details Dialog ──────────────────────

class InternalExamDetailsDialog(ctk.CTkToplevel):
    """Collect exam-specific details before generating Internal Exam sheet."""

    def __init__(self, master, subject_name: str = "", semester: str = ""):
        super().__init__(master)
        self.title("Internal Exam Details")
        self.geometry("440x340")
        self.resizable(False, False)
        self.grab_set()
        self.result: Optional[Dict] = None
        self.configure(fg_color=COLOR_BG)

        ctk.CTkLabel(self, text="Exam Sheet Details", font=FONT_HEADING,
                     text_color=COLOR_TEXT).pack(pady=(18, 6))
        if subject_name:
            ctk.CTkLabel(self, text=f"Subject: {subject_name}", font=FONT_SMALL,
                         text_color=COLOR_SUBTEXT).pack()
        Separator(self).pack(fill="x", padx=20, pady=(8, 0))

        form = CardFrame(self)
        form.pack(fill="both", expand=True, padx=20, pady=10)
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(form, text="Exam Type", font=FONT_BODY,
                     text_color=COLOR_SUBTEXT, anchor="w").grid(
            row=0, column=0, padx=(14, 8), pady=6, sticky="w")
        self._exam_type_var = ctk.StringVar(value="Mid-Term")
        ctk.CTkComboBox(
            form, variable=self._exam_type_var,
            values=["Mid-Term", "Pre-Board", "Final", "Internal"],
            width=240, font=FONT_BODY, fg_color=COLOR_ENTRY_BG,
            button_color=COLOR_ACCENT, dropdown_fg_color=COLOR_CARD,
        ).grid(row=0, column=1, padx=(0, 14), pady=6, sticky="ew")

        for idx, (label, attr, default) in enumerate([
            ("Date of Exam",  "_date_var",  ""),
            ("Full Marks",    "_fm_var",    "20"),
            ("Academic Year", "_year_var",  str(NEPALI_YEAR)),
        ], start=1):
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=idx, column=0, padx=(14, 8), pady=6, sticky="w")
            var = ctk.StringVar(value=default)
            setattr(self, attr, var)
            ctk.CTkEntry(form, textvariable=var, width=240, font=FONT_BODY,
                         fg_color=COLOR_ENTRY_BG,
                         border_color=COLOR_BORDER).grid(
                row=idx, column=1, padx=(0, 14), pady=6, sticky="ew")

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=10)
        ctk.CTkButton(btn_row, text="Cancel", width=110, font=FONT_BODY,
                      fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                      corner_radius=8, command=self.destroy).pack(side="left", padx=8)
        ctk.CTkButton(btn_row, text="Generate", width=130,
                      font=("Segoe UI", 12, "bold"), corner_radius=8,
                      fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                      command=self._save).pack(side="left", padx=8)

    def _save(self) -> None:
        self.result = {
            "exam_type":     self._exam_type_var.get(),
            "exam_date":     self._date_var.get(),
            "full_marks":    self._fm_var.get(),
            "academic_year": self._year_var.get(),
        }
        self.destroy()


# ─────────────────────── Marks Ledger Mapping Dialog ───────────────────────

class MarksLedgerMappingDialog(ctk.CTkToplevel):
    """Collect Full Marks and Pass Marks for Mid-Term and Pre-Board columns."""

    def __init__(self, master, course_code: str = "", subject_name: str = ""):
        super().__init__(master)
        self.title("Marks Ledger – Column Mapping")
        self.geometry("500x320")
        self.resizable(False, False)
        self.grab_set()
        self.result: Optional[Dict] = None
        self.configure(fg_color=COLOR_BG)

        cfg = me.get_marks_config(course_code) if course_code else me._DEFAULT_MARKS

        ctk.CTkLabel(self, text="Marks Column Mapping", font=FONT_HEADING,
                     text_color=COLOR_TEXT).pack(pady=(18, 4))
        ctk.CTkLabel(self, text=f"Subject: {subject_name}", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack()
        Separator(self).pack(fill="x", padx=20, pady=(8, 0))

        form = CardFrame(self)
        form.pack(fill="both", expand=True, padx=20, pady=(0, 10))
        form.grid_columnconfigure(1, weight=1)

        rows_def = [
            ("Mid-Term · Full Marks",  "_mt_fm", str(cfg["total"])),
            ("Mid-Term · Pass Marks",  "_mt_pm", ""),
            ("Pre-Board · Full Marks", "_pb_fm", str(cfg["total"])),
            ("Pre-Board · Pass Marks", "_pb_pm", ""),
        ]

        for i, (label, attr, default) in enumerate(rows_def):
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=i, column=0, padx=(14, 8), pady=5, sticky="w")
            var = ctk.StringVar(value=default)
            setattr(self, attr, var)
            ctk.CTkEntry(form, textvariable=var, width=240, font=FONT_BODY,
                         fg_color=COLOR_ENTRY_BG,
                         border_color=COLOR_BORDER).grid(
                row=i, column=1, padx=(0, 14), pady=5, sticky="ew")

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=10)
        ctk.CTkButton(btn_row, text="Cancel", width=110, font=FONT_BODY,
                      fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                      corner_radius=8, command=self.destroy).pack(side="left", padx=8)
        ctk.CTkButton(btn_row, text="Generate", width=140,
                      font=("Segoe UI", 12, "bold"), corner_radius=8,
                      fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                      command=self._save).pack(side="left", padx=8)

    def _save(self) -> None:
        self.result = {
            "midterm_fm":  self._mt_fm.get(),
            "midterm_pm":  self._mt_pm.get(),
            "preboard_fm": self._pb_fm.get(),
            "preboard_pm": self._pb_pm.get(),
        }
        self.destroy()


# ──────────────────────────── Generate Panel ───────────────────────────────

class GeneratePanel(ctk.CTkFrame):
    def __init__(self, master, app, students_panel=None, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._selected_template: str = ""
        self._sem_num_map: Dict[str, int] = {}
        self._subj_map: Dict[str, Dict] = {}
        self._config_widgets: Dict[str, Any] = {}
        self._tpl_buttons: Dict[str, ctk.CTkButton] = {}
        self._build()

    def _build(self) -> None:
        SectionTitle(self, "Generate Documents").pack(anchor="w", padx=4, pady=(0, 16))

        content = ctk.CTkFrame(self, fg_color="transparent")
        content.pack(fill="both", expand=True)
        content.grid_columnconfigure(0, minsize=230, weight=0)
        content.grid_columnconfigure(1, weight=1)
        content.grid_rowconfigure(0, weight=1)

        # ── Left: Template list ──────────────────────────────────────────
        left_card = CardFrame(content)
        left_card.grid(row=0, column=0, padx=(0, 10), sticky="nsew")
        left_card.grid_rowconfigure(1, weight=1)
        left_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(left_card, text="Templates", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).grid(row=0, column=0,
                                                  padx=14, pady=(12, 4), sticky="w")
        self._tpl_list = ctk.CTkScrollableFrame(
            left_card, fg_color="transparent",
            scrollbar_button_color=COLOR_BORDER,
            scrollbar_button_hover_color=COLOR_HOVER,
        )
        self._tpl_list.grid(row=1, column=0, sticky="nsew", padx=6, pady=(0, 8))

        # ── Right: Config card ──────────────────────────────────────────
        self._right_card = CardFrame(content)
        self._right_card.grid(row=0, column=1, sticky="nsew")
        self._right_card.grid_rowconfigure(2, weight=1)
        self._right_card.grid_columnconfigure(0, weight=1)

        hdr_row = ctk.CTkFrame(self._right_card, fg_color="transparent")
        hdr_row.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 0))
        self._tpl_name_lbl = ctk.CTkLabel(
            hdr_row, text="Select a template →", font=FONT_SUBHEAD,
            text_color=COLOR_TEXT, anchor="w")
        self._tpl_name_lbl.pack(side="left")
        self._type_badge_lbl = ctk.CTkLabel(
            hdr_row, text="", font=FONT_SMALL,
            text_color=COLOR_SUBTEXT, anchor="e")
        self._type_badge_lbl.pack(side="right")

        Separator(self._right_card).grid(row=1, column=0, sticky="ew",
                                          padx=16, pady=(8, 0))

        self._config_scroll = ctk.CTkScrollableFrame(
            self._right_card, fg_color="transparent",
            scrollbar_button_color=COLOR_BORDER,
            scrollbar_button_hover_color=COLOR_HOVER,
        )
        self._config_scroll.grid(row=2, column=0, sticky="nsew", padx=4, pady=4)
        self._config_scroll.grid_columnconfigure(0, weight=1)
        self._config_scroll.grid_columnconfigure(1, weight=1)

        footer = ctk.CTkFrame(self._right_card, fg_color=COLOR_ENTRY_BG,
                               corner_radius=8)
        footer.grid(row=3, column=0, sticky="ew", padx=12, pady=(4, 12))

        self._preview_lbl = ctk.CTkLabel(
            footer, text="", font=FONT_SMALL,
            text_color=COLOR_SUBTEXT, anchor="w")
        self._preview_lbl.pack(anchor="w", padx=14, pady=(10, 4))

        btn_row = ctk.CTkFrame(footer, fg_color="transparent")
        btn_row.pack(anchor="w", padx=8, pady=(0, 10))

        self._gen_btn = ctk.CTkButton(
            btn_row, text="Generate Document",
            font=("Segoe UI", 13, "bold"), width=210, height=42,
            fg_color=COLOR_ACCENT, hover_color="#3a75e0",
            corner_radius=10, command=self._do_generate,
        )
        self._gen_btn.pack(side="left", padx=6)
        ctk.CTkButton(
            btn_row, text="Open Output Folder",
            font=FONT_BODY, width=160, height=42,
            fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
            corner_radius=10, command=lambda: open_folder(OUTPUT_DOCUMENTS_DIR),
        ).pack(side="left", padx=4)

        self._refresh_templates()

    # ── Template list ────────────────────────────────────────────────────

    def refresh(self) -> None:
        self._refresh_templates()

    def refresh_students(self) -> None:
        self.refresh()

    def _refresh_templates(self) -> None:
        for w in self._tpl_list.winfo_children():
            w.destroy()
        self._tpl_buttons.clear()

        available = ge.list_available_templates()
        if not available:
            ctk.CTkLabel(self._tpl_list, text="No templates found",
                         font=FONT_SMALL, text_color=COLOR_SUBTEXT).pack(pady=20)
            return

        TYPE_COLORS = {
            "class_basic":    COLOR_ACCENT2,
            "class_marks":    COLOR_WARNING,
            "single_subject": COLOR_ACCENT,
            "coverpage":      "#b48ead",
        }

        for name in available:
            info    = ge.get_template_info(name)
            display = info.get("display", name)
            ttype   = info.get("type", "")
            dot_col = TYPE_COLORS.get(ttype, COLOR_SUBTEXT)

            row = ctk.CTkFrame(self._tpl_list, fg_color="transparent")
            row.pack(fill="x", pady=2)

            btn = ctk.CTkButton(
                row, text=f"  {display}",
                font=FONT_BODY, height=36, anchor="w",
                fg_color="transparent", hover_color=COLOR_HOVER,
                text_color=COLOR_TEXT, corner_radius=8,
                command=lambda n=name: self._on_template_select(n),
            )
            btn.pack(side="left", fill="x", expand=True, padx=(4, 2))

            ctk.CTkLabel(row, text="●", font=FONT_SMALL,
                         text_color=dot_col, width=20,
                         ).pack(side="right", padx=(0, 8))

            self._tpl_buttons[name] = btn

        if available:
            self._on_template_select(available[0])

    def _on_template_select(self, name: str) -> None:
        for n, b in self._tpl_buttons.items():
            b.configure(
                fg_color=COLOR_ACCENT if n == name else "transparent",
                text_color="white"    if n == name else COLOR_TEXT,
            )
        self._selected_template = name
        info = ge.get_template_info(name)
        self._tpl_name_lbl.configure(text=info.get("display", name))
        self._type_badge_lbl.configure(text=self._type_label(info.get("type", "")))
        self._build_config_area(info)

    @staticmethod
    def _type_label(ttype: str) -> str:
        return {
            "class_basic":    "Class-level · students only",
            "class_marks":    "Class-level · includes marks",
            "single_subject": "Single document · header only",
            "coverpage":      "Single document · custom text",
        }.get(ttype, "")

    # ── Config area ──────────────────────────────────────────────────────

    def _build_config_area(self, info: Dict) -> None:
        for w in self._config_scroll.winfo_children():
            w.destroy()
        self._config_widgets.clear()
        self._subj_map.clear()

        f = self._config_scroll
        ttype = info.get("type", "")
        extra = info.get("extra_fields", [])
        r = 0

        def lbl(text, row, col):
            ctk.CTkLabel(f, text=text, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=row, column=col, padx=(14, 6), pady=(8, 2), sticky="w")

        def combo(var, row, col, values, cmd=None, cspan=1, px=(6, 14)):
            w = ctk.CTkComboBox(
                f, variable=var, values=values or ["—"], font=FONT_BODY,
                fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
                dropdown_fg_color=COLOR_CARD, command=cmd,
            )
            w.grid(row=row, column=col, padx=px, pady=(0, 8),
                   sticky="ew", columnspan=cspan)
            return w

        def entry(var, row, col, cspan=1, px=(6, 14)):
            e = ctk.CTkEntry(f, textvariable=var, font=FONT_BODY,
                             fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER)
            e.grid(row=row, column=col, padx=px, pady=(0, 8),
                   sticky="ew", columnspan=cspan)
            return e

        if ttype == "coverpage":
            lbl("Document Title", r, 0); r += 1
            title_var = ctk.StringVar(value="Students Attendance Register")
            entry(title_var, r, 0, cspan=2); r += 1
            self._config_widgets["title_var"] = title_var

            lbl("Year (e.g. 2083)", r, 0)
            lbl("Semester (optional)", r, 1); r += 1
            year_var = ctk.StringVar(value=str(NEPALI_YEAR))
            entry(year_var, r, 0, px=(6, 4))
            sem_var = ctk.StringVar()
            sem_combo_w = combo(sem_var, r, 1, [], px=(4, 14)); r += 1
            self._config_widgets["year_var"] = year_var
            self._config_widgets["semester_var"] = sem_var
            self._config_widgets["semester_combo"] = sem_combo_w
            self._populate_sems()

            lbl("Name of Faculty (optional)", r, 0)
            lbl("Subject (optional)", r, 1); r += 1
            faculty_var    = ctk.StringVar()
            cp_subject_var = ctk.StringVar()
            entry(faculty_var,    r, 0, px=(6, 4))
            entry(cp_subject_var, r, 1, px=(4, 14)); r += 1
            self._config_widgets["faculty_var"]     = faculty_var
            self._config_widgets["cp_subject_var"]  = cp_subject_var

            lbl("Class Time (optional)", r, 0); r += 1
            class_time_var = ctk.StringVar()
            entry(class_time_var, r, 0, cspan=2); r += 1
            self._config_widgets["class_time_var"] = class_time_var

        elif ttype == "single_subject":
            lbl("Semester", r, 0)
            lbl("Subject", r, 1); r += 1
            sem_var  = ctk.StringVar()
            subj_var = ctk.StringVar()
            sem_combo_w  = combo(sem_var,  r, 0, [],
                                 cmd=lambda v: self._on_sem_change(v),
                                 px=(6, 4))
            subj_combo_w = combo(subj_var, r, 1, [], px=(4, 14)); r += 1
            self._config_widgets.update({
                "semester_var": sem_var, "semester_combo": sem_combo_w,
                "subject_var":  subj_var, "subject_combo":  subj_combo_w,
            })
            self._populate_sems()

        else:  # class_basic / class_marks
            lbl("Semester", r, 0)
            lbl("Batch", r, 1); r += 1
            sem_var   = ctk.StringVar()
            batch_var = ctk.StringVar()
            sem_combo_w   = combo(sem_var,   r, 0, [],
                                  cmd=lambda v: self._on_sem_change(v),
                                  px=(6, 4))
            batch_combo_w = combo(batch_var, r, 1, [],
                                  cmd=lambda v: self._on_batch_change(v),
                                  px=(4, 14)); r += 1
            lbl("Subject", r, 0); r += 1
            subj_var = ctk.StringVar()
            subj_combo_w = combo(subj_var, r, 0, [], cspan=2,
                                 cmd=lambda v: self._update_preview()); r += 1
            self._config_widgets.update({
                "semester_var":  sem_var,   "semester_combo":  sem_combo_w,
                "batch_var":     batch_var, "batch_combo":     batch_combo_w,
                "subject_var":   subj_var,  "subject_combo":   subj_combo_w,
            })

            if "faculty_name" in extra:
                lbl("Faculty Name", r, 0); r += 1
                fac_var = ctk.StringVar()
                entry(fac_var, r, 0, cspan=2); r += 1
                self._config_widgets["faculty_name_var"] = fac_var

            self._populate_sems()   # also triggers _populate_batches(sem_num) via _on_sem_change

        self._update_preview()

    # ── Dropdown population ──────────────────────────────────────────────

    def _populate_sems(self) -> None:
        try:
            nums = me.get_semesters()
        except Exception:
            nums = []
        labels = [me.sem_display_label(n) for n in nums]
        self._sem_num_map = dict(zip(labels, nums))
        sem_combo = self._config_widgets.get("semester_combo")
        if sem_combo:
            sem_combo.configure(values=labels if labels else ["—"])
        sem_var = self._config_widgets.get("semester_var")
        if labels and sem_var is not None:
            sem_var.set(labels[0])
            self._on_sem_change(labels[0])

    def _populate_batches(self, sem_num: Optional[int] = None) -> None:
        """Populate batch dropdown. When sem_num is given, shows only qualified batches."""
        if sem_num is not None:
            primary = me.expected_batch_for_semester(sem_num)
            batches = db.get_qualified_batches(sem_num, primary)
            if not batches:
                batches = sorted(
                    {s["batch"] for s in db.get_all_students() if s.get("batch")},
                    reverse=True,
                )
        else:
            batches = db.get_distinct_values("batch")
        batch_combo = self._config_widgets.get("batch_combo")
        if batch_combo:
            batch_combo.configure(values=batches if batches else ["—"])
        batch_var = self._config_widgets.get("batch_var")
        if batches and batch_var is not None:
            batch_var.set(batches[0])    # newest/most-relevant batch first
            self._on_batch_change(batches[0])

    def _on_sem_change(self, value: str = "") -> None:
        sem_val = value or (
            self._config_widgets["semester_var"].get()
            if "semester_var" in self._config_widgets else "")
        sem_num = self._sem_num_map.get(sem_val)
        # Refresh batch dropdown to show only batches qualified for this semester
        if sem_num is not None and "batch_combo" in self._config_widgets:
            self._populate_batches(sem_num)
        else:
            batch_var = self._config_widgets.get("batch_var")
            batch = batch_var.get() if batch_var else ""
            self._load_subjects(sem_val, batch)
            self._update_preview()

    def _on_batch_change(self, value: str = "") -> None:
        sem_var = self._config_widgets.get("semester_var")
        sem = sem_var.get() if sem_var else ""
        batch = value or (
            self._config_widgets["batch_var"].get()
            if "batch_var" in self._config_widgets else "")
        self._load_subjects(sem, batch)
        self._update_preview()

    def _load_subjects(self, sem_label: str, batch: str = "") -> None:
        subj_combo = self._config_widgets.get("subject_combo")
        subj_var   = self._config_widgets.get("subject_var")
        if subj_combo is None or subj_var is None:
            return
        sem_num = self._sem_num_map.get(sem_label)
        if sem_num is None:
            subj_combo.configure(values=["—"])
            subj_var.set("—")
            return
        table = me.syllabus_for_batch(batch) if batch else "new_syllabus"
        try:
            subjects = me.get_subjects(sem_num, table)
        except Exception:
            subjects = []
        self._subj_map = {
            f"{s['course_code']} – {s['subject_name']}": s for s in subjects
        }
        opts = list(self._subj_map.keys())
        subj_combo.configure(values=opts if opts else ["—"])
        subj_var.set(opts[0] if opts else "—")
        self._update_preview()

    def _update_preview(self) -> None:
        if not self._selected_template:
            self._preview_lbl.configure(text="")
            return
        info  = ge.get_template_info(self._selected_template)
        ttype = info.get("type", "")
        cw    = self._config_widgets
        if ttype in ("class_basic", "class_marks"):
            sem   = cw.get("semester_var", ctk.StringVar()).get()
            batch = cw.get("batch_var",    ctk.StringVar()).get()
            if sem and batch and sem != "—" and batch != "—":
                try:
                    n = len(db.filter_students(batch=batch))
                    self._preview_lbl.configure(
                        text=f"  {n} student{'s' if n != 1 else ''} "
                             f"in Batch {batch} · {sem}")
                except Exception:
                    self._preview_lbl.configure(text="")
            else:
                self._preview_lbl.configure(text="  Select semester and batch")
        elif ttype == "single_subject":
            sem = cw.get("semester_var", ctk.StringVar()).get()
            self._preview_lbl.configure(
                text=f"  Header-only document — {sem}" if sem and sem != "—" else "")
        else:
            self._preview_lbl.configure(text="")

    # ── Generate ──────────────────────────────────────────────────────────

    def _do_generate(self) -> None:
        name = self._selected_template
        if not name:
            self._app.notify("Select a template first.", "warning")
            return
        info  = ge.get_template_info(name)
        ttype = info.get("type", "")
        cw    = self._config_widgets

        def _get(key: str) -> str:
            v = cw.get(key)
            return v.get() if v is not None else ""

        sem        = _get("semester_var")                         # display label
        sem_num    = self._sem_num_map.get(sem)
        sem_db     = str(sem_num) if sem_num is not None else sem  # canonical "1"–"8"
        batch      = _get("batch_var")
        subj_key   = _get("subject_var")
        subj_info  = self._subj_map.get(subj_key, {})
        course_code  = subj_info.get("course_code", "")
        subject_name = subj_info.get("subject_name", subj_key)

        def _run(fn, *args, **kw):
            self._gen_btn.configure(state="disabled", text="Generating…")
            def _worker():
                try:
                    path = fn(*args, **kw)
                    self.after(0, self._on_done, path)
                except Exception as exc:
                    logger.exception("generate_engine error: %s", exc)
                    self.after(0, self._on_err, str(exc))
            threading.Thread(target=_worker, daemon=True).start()

        if ttype == "coverpage":
            title = _get("title_var")
            year  = _get("year_var")
            if not title or not year:
                self._app.notify("Enter document title and year.", "warning")
                return
            _run(ge.generate_coverpage, title, year, sem_db,
                 _get("faculty_var"), _get("cp_subject_var"), _get("class_time_var"))

        elif ttype == "single_subject":
            if not sem or sem == "—" or not subj_key or subj_key == "—":
                self._app.notify("Select a semester and subject.", "warning")
                return
            if "Facuilty" in name or "Faculty" in name:
                _run(ge.generate_faculty_attendance, subject_name, sem_db)
            else:
                _run(ge.generate_teacher_logbook, subject_name, sem_db)

        elif ttype == "class_basic":
            if not sem or sem == "—" or not batch or batch == "—":
                self._app.notify("Select semester and batch.", "warning")
                return
            if not subj_key or subj_key == "—":
                self._app.notify("Select a subject.", "warning")
                return
            if "Attendance" in name:
                fac = _get("faculty_name_var")
                _run(ge.generate_attendance, sem_db, batch, subject_name, fac)
            else:
                _run(ge.generate_assignment, sem_db, batch, subject_name)

        elif ttype == "class_marks":
            if not sem or sem == "—" or not batch or batch == "—":
                self._app.notify("Select semester and batch.", "warning")
                return
            if not course_code:
                self._app.notify("Select a valid subject.", "warning")
                return
            if "Internal_exam" in name or "Internal" in name:
                dlg = InternalExamDetailsDialog(self._app, subject_name, sem)
                self._app.wait_window(dlg)
                if dlg.result is None:
                    return
                d = dlg.result
                _run(ge.generate_internal_exam,
                     sem_db, batch, course_code, subject_name,
                     d["exam_type"], d["exam_date"],
                     d["full_marks"], d["academic_year"])
            else:  # Marks Ledger
                dlg = MarksLedgerMappingDialog(self._app, course_code, subject_name)
                self._app.wait_window(dlg)
                if dlg.result is None:
                    return
                d = dlg.result
                _run(ge.generate_marks_ledger,
                     sem_db, batch, course_code, subject_name,
                     d["midterm_fm"], d["midterm_pm"],
                     d["preboard_fm"], d["preboard_pm"])

    def _on_done(self, path: str) -> None:
        self._gen_btn.configure(state="normal", text="Generate Document")
        self._app.notify(f"Saved: {os.path.basename(path)}", "success")
        self._app.dashboard.refresh()
        open_file(path)

    def _on_err(self, msg: str) -> None:
        self._gen_btn.configure(state="normal", text="Generate Document")
        self._app.notify(f"Generation failed: {msg}", "error")


class ImportPanel(ctk.CTkFrame):
    def __init__(self, master, app, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._build()

    def _build(self) -> None:
        SectionTitle(self, "Import Excel").pack(anchor="w", padx=4, pady=(0, 16))

        drop_card = CardFrame(self)
        drop_card.pack(fill="x", pady=(0, 16))
        inner = ctk.CTkFrame(drop_card, fg_color="transparent")
        inner.pack(expand=True, pady=30)
        ctk.CTkLabel(inner, text="📥", font=("Segoe UI", 48)).pack()
        ctk.CTkLabel(inner, text="Select an Excel (.xlsx) file to import",
                     font=FONT_SUBHEAD, text_color=COLOR_SUBTEXT).pack(pady=6)
        IconButton(inner, text="Browse File", icon="📂",
                   fg_color=COLOR_ACCENT, hover_color="#3a75e0",
                   width=180, height=44,
                   command=self._browse).pack(pady=8)

        self._path_var = ctk.StringVar(value="No file selected")
        ctk.CTkLabel(self, textvariable=self._path_var, font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(pady=(0, 10))

        # Preview area
        prev_card = CardFrame(self)
        prev_card.pack(fill="both", expand=True)
        ctk.CTkLabel(prev_card, text="Preview (first 5 rows)",
                     font=FONT_SUBHEAD, text_color=COLOR_TEXT
                     ).pack(anchor="w", padx=14, pady=(12, 6))
        self._preview = ctk.CTkTextbox(prev_card, font=FONT_MONO,
                                       fg_color=COLOR_ENTRY_BG,
                                       text_color=COLOR_ACCENT2,
                                       state="disabled")
        self._preview.pack(fill="both", expand=True, padx=14, pady=(0, 14))

        self._import_btn = IconButton(
            self, text="Import to Database", icon="💾",
            fg_color=COLOR_ACCENT2, hover_color="#2db38a",
            font=("Segoe UI", 13, "bold"), width=220, height=46,
            state="disabled", command=self._do_import,
        )
        self._import_btn.pack(pady=10)
        self._pending_path: str = ""

    def _browse(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        self._pending_path = path
        self._path_var.set(truncate(path, 70))
        ok, df, err = ei.get_excel_preview(path)
        self._preview.configure(state="normal")
        self._preview.delete("1.0", "end")
        if ok:
            self._preview.insert("end", df.to_string(index=False))
            self._import_btn.configure(state="normal")
        else:
            self._preview.insert("end", f"Error: {err}")
            self._import_btn.configure(state="disabled")
        self._preview.configure(state="disabled")

    def _do_import(self) -> None:
        if not self._pending_path:
            return
        self._import_btn.configure(state="disabled", text="Importing…")
        ok, msg, stats = ei.import_excel(self._pending_path)
        self._import_btn.configure(state="normal", text="💾  Import to Database")
        self._app.notify(msg, "success" if ok else "error")
        if ok:
            self._app.students_panel.refresh()
            self._app.dashboard.refresh()


# ─────────────────────────── Internal Marks Panel ──────────────────────────

class MarksPanel(ctk.CTkFrame):
    def __init__(self, master, app, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._entry_rows: List[Dict] = []
        self._subj_map:   Dict[str, str] = {}  # display label → course_code
        self._sem_num_map: Dict[str, int] = {}  # "Yr 1 – Sem 1" → 1
        self._current_course    = ""
        self._current_sem_text  = ""   # full label for exam sheet / status
        self._current_sem_num: Optional[int] = None
        self._current_batch     = ""
        self._current_hist      = False
        self._viva_mode         = False   # True for Project / Internship subjects
        self._build()
        self._populate_semesters()

    # ── Build UI ──────────────────────────────────────────────────────────

    def _build(self) -> None:
        self._hist_var = ctk.BooleanVar(value=False)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", pady=(0, 10))
        SectionTitle(top, "Internal Marks").pack(side="left")

        # Filter card
        fc = CardFrame(self)
        fc.pack(fill="x", pady=(0, 6))
        fr = ctk.CTkFrame(fc, fg_color="transparent")
        fr.pack(fill="x", padx=12, pady=10)

        ctk.CTkLabel(fr, text="Semester", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="left")
        self._sem_var = ctk.StringVar()
        self._sem_combo = ctk.CTkComboBox(
            fr, variable=self._sem_var, values=["—"],
            width=140, font=FONT_BODY,
            fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
            dropdown_fg_color=COLOR_CARD,
            command=self._on_sem_change,
        )
        self._sem_combo.pack(side="left", padx=(4, 14))

        ctk.CTkLabel(fr, text="Subject", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="left")
        self._subj_var = ctk.StringVar()
        self._subj_combo = ctk.CTkComboBox(
            fr, variable=self._subj_var, values=["—"],
            width=330, font=FONT_BODY,
            fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
            dropdown_fg_color=COLOR_CARD,
        )
        self._subj_combo.pack(side="left", padx=(4, 14))

        ctk.CTkLabel(fr, text="Batch", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack(side="left")
        self._batch_var = ctk.StringVar(value="All")
        self._batch_combo = ctk.CTkComboBox(
            fr, variable=self._batch_var, values=["All"],
            width=120, font=FONT_BODY,
            fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
            dropdown_fg_color=COLOR_CARD,
            command=self._on_batch_change,
        )
        self._batch_combo.pack(side="left", padx=(4, 14))

        ctk.CTkCheckBox(
            fr, text="All batches (history)",
            variable=self._hist_var,
            font=FONT_SMALL, text_color=COLOR_SUBTEXT,
            checkbox_width=16, checkbox_height=16,
            command=self._on_hist_change,
        ).pack(side="left", padx=(0, 14))

        IconButton(
            fr, text="Load Students", icon="📋",
            fg_color=COLOR_ACCENT, hover_color="#3a75e0",
            width=160, command=self._load_students,
        ).pack(side="left")

        self._status_var = ctk.StringVar(
            value="Select a semester and subject, then click Load.")
        ctk.CTkLabel(self, textvariable=self._status_var, font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT, anchor="w").pack(
                     anchor="w", padx=4, pady=(0, 4))

        # Table card
        tc = CardFrame(self)
        tc.pack(fill="both", expand=True, pady=(0, 0))
        tc.grid_rowconfigure(1, weight=1)
        tc.grid_columnconfigure(0, weight=1)

        # Column header bar (rebuilt dynamically in _rebuild_header)
        self._hdr_frame = ctk.CTkFrame(tc, fg_color=COLOR_SIDEBAR, corner_radius=8)
        self._hdr_frame.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 2))
        self._rebuild_header(single_assess=False)

        self._scroll = ctk.CTkScrollableFrame(tc, fg_color="transparent")
        self._scroll.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))

        # Action buttons — Row 1: data management
        br1 = ctk.CTkFrame(self, fg_color="transparent")
        br1.pack(pady=(8, 2))

        self._save_btn = IconButton(
            br1, text="Save All Marks", icon="💾",
            fg_color=COLOR_ACCENT2, hover_color="#2db38a",
            font=("Segoe UI", 12, "bold"), width=180, height=40,
            command=self._save_all,
        )
        self._save_btn.pack(side="left", padx=6)

        self._export_btn = IconButton(
            br1, text="Export to Excel", icon="📤",
            fg_color=COLOR_ACCENT, hover_color="#3a75e0",
            width=160, height=40, command=self._export,
        )
        self._export_btn.pack(side="left", padx=6)

        IconButton(
            br1, text="Import from Excel", icon="📥",
            fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
            width=170, height=40, command=self._import,
        ).pack(side="left", padx=6)

        IconButton(
            br1, text="Open Output Folder", icon="📂",
            fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
            width=165, height=40,
            command=lambda: open_folder(OUTPUT_MARKS_DIR),
        ).pack(side="left", padx=6)

        # Action buttons — Row 2: document generation
        br2 = ctk.CTkFrame(self, fg_color="transparent")
        br2.pack(pady=(2, 10))

        IconButton(
            br2, text="Print Exam Sheet", icon="🖨",
            fg_color="#7c3aed", hover_color="#6d28d9",
            font=("Segoe UI", 12, "bold"), width=180, height=40,
            command=self._print_exam_sheet,
        ).pack(side="left", padx=6)

        IconButton(
            br2, text="Viva & Attend Sheet", icon="📋",
            fg_color="#0e7490", hover_color="#0c6478",
            font=("Segoe UI", 12, "bold"), width=200, height=40,
            command=self._gen_viva_attend,
        ).pack(side="left", padx=6)

        # Viva mode badge — revealed when a Project/Internship subject is loaded
        self._viva_badge = ctk.CTkLabel(
            br2, text="  ⚡ Project / Viva Mode  ",
            font=("Segoe UI", 11, "bold"),
            text_color="#ffffff",
            fg_color="#0e7490",
            corner_radius=8,
        )

    # ── Header rebuild ────────────────────────────────────────────────────

    def _rebuild_header(self, single_assess: bool, viva_mode: bool = False,
                        cfg: dict = None) -> None:
        if cfg is None:
            cfg = me._DEFAULT_MARKS
        for w in self._hdr_frame.winfo_children():
            w.destroy()
        cols = [("S.No", 52), ("Student Name", 230)]
        if viva_mode:
            vm = me._VIVA_MARKS
            cols += [
                (f"Documentation ({vm['documentation']})",      150),
                (f"Pres. & Viva ({vm['presentation_viva']})",   150),
                (f"Level of Work ({vm['level_of_work']})",      150),
                ("Total",                                         90),
            ]
        elif single_assess:
            cols.append(("Internal Assessment (100)", 400))
        else:
            cols += [
                (f"Assignment ({cfg['assignment']})",   130),
                (f"Attendance ({cfg['attendance']})",   130),
                (f"Examination ({cfg['examination']})", 140),
                ("Total",                                90),
            ]
        for label, width in cols:
            ctk.CTkLabel(
                self._hdr_frame, text=label, width=width,
                font=("Segoe UI", 10, "bold"),
                text_color=COLOR_SUBTEXT, anchor="center",
            ).pack(side="left", padx=2, pady=8)

    # ── Semester / Subject population ─────────────────────────────────────

    def _populate_semesters(self) -> None:
        try:
            nums   = me.get_semesters()
            labels = [me.sem_display_label(n) for n in nums]
            self._sem_num_map = dict(zip(labels, nums))
            self._sem_combo.configure(values=labels if labels else ["—"])
            if labels:
                self._sem_var.set(labels[0])
                self._on_sem_change(labels[0])
        except Exception as exc:
            logger.exception("Cannot load semesters: %s", exc)

    def _on_sem_change(self, value: str = "") -> None:
        sem_num = self._sem_num_map.get(value or self._sem_var.get())
        if sem_num is None:
            return
        self._refresh_batch_list(sem_num)
        # Refresh subjects using whichever batch is currently selected
        self._on_batch_change(self._batch_var.get())

    def _on_batch_change(self, value: str = "") -> None:
        """Refresh subject list when batch changes — picks correct syllabus table."""
        sem_num = self._sem_num_map.get(self._sem_var.get())
        if sem_num is None:
            return
        batch = value or self._batch_var.get()
        if batch and batch != "All":
            table = me.syllabus_for_batch(batch)
        else:
            # No specific batch: default to new syllabus as a preview
            table = "new_syllabus"
        subjects = me.get_subjects(sem_num, table)
        self._subj_map = {
            f"{s['course_code']} – {s['subject_name']}": s["course_code"]
            for s in subjects
        }
        display = list(self._subj_map.keys())
        self._subj_combo.configure(values=display if display else ["—"])
        if display:
            self._subj_var.set(display[0])

    def _refresh_batch_list(self, sem_num: int) -> None:
        """Populate batch dropdown with every batch relevant for sem_num.

        Auto-selects the primary (current-year) batch when it exists, otherwise
        the first qualified batch, so subjects update immediately on semester change.
        """
        primary = me.expected_batch_for_semester(sem_num)
        batches = db.get_qualified_batches(sem_num, primary)
        if not batches:
            batches = sorted({s["batch"] for s in db.get_all_students() if s.get("batch")})
        self._batch_combo.configure(values=["All"] + batches)
        primary_str = str(primary)
        if primary_str in batches:
            self._batch_var.set(primary_str)
        elif batches:
            self._batch_var.set(batches[0])
        else:
            self._batch_var.set("All")

    def _on_hist_change(self) -> None:
        """History checkbox toggled — batch list is identical for both modes; preserve selection."""
        pass

    # ── Load students ─────────────────────────────────────────────────────

    def _load_students(self) -> None:
        course_code = self._subj_map.get(self._subj_var.get())
        if not course_code:
            self._app.notify("Select a valid subject first.", "warning")
            return
        sem_num   = self._sem_num_map.get(self._sem_var.get())
        sem_db    = str(sem_num) if sem_num is not None else ""
        batch     = self._batch_var.get()
        hist_mode = self._hist_var.get()
        if batch == "All":
            self._app.notify("Please select a specific batch before loading.", "warning")
            return

        # Detect whether this is a Project/Internship subject (viva mode)
        table = me.syllabus_for_batch(batch)
        subj_info = me.get_subject(course_code, table)
        self._viva_mode = (
            subj_info is not None
            and subj_info.get("subject_type", "") in me._VIVA_SUBJECT_TYPES
        )

        rows = db.get_marks_for_subject(
            course_code, semester=sem_db, batch=batch, history_mode=hist_mode
        )
        # History mode uses INNER JOIN — returns nothing when no marks are recorded yet.
        # Auto-fall back to normal mode so the user can enter marks.
        if not rows and hist_mode:
            rows = db.get_marks_for_subject(
                course_code, semester=sem_db, batch=batch, history_mode=False
            )
            if rows:
                self._hist_var.set(False)
                hist_mode = False
        self._current_course   = course_code
        self._current_sem_num  = sem_num
        # Full label used in report headers and exam sheet
        self._current_sem_text = (
            me.year_sem_label(sem_num) if sem_num is not None else self._sem_var.get()
        )
        self._current_batch    = batch
        self._current_hist     = hist_mode
        self._render_rows(rows)

        # Show/hide viva mode badge next to the Viva & Attend Sheet button
        if self._viva_mode:
            self._viva_badge.pack(side="left", padx=12)
        else:
            self._viva_badge.pack_forget()

        mode_note = "  ⚡ Project/Viva Mode" if self._viva_mode else ""
        hist_note = "  [history]" if hist_mode else ""
        self._status_var.set(
            f"{len(rows)} student(s) loaded  |  {course_code}  |  "
            f"{self._current_sem_text}" + (f"  |  batch: {batch}" if batch else "")
            + mode_note + hist_note
        )

    def _render_rows(self, rows: List[Dict]) -> None:
        for w in self._scroll.winfo_children():
            w.destroy()
        self._entry_rows.clear()

        single_assess = me.is_single_assessment(self._current_course)
        cfg = me.get_marks_config(self._current_course)
        self._rebuild_header(single_assess, self._viva_mode, cfg)

        for i, row in enumerate(rows):
            bg = COLOR_ROW_ODD if i % 2 else COLOR_ROW_EVEN
            fr = ctk.CTkFrame(self._scroll, fg_color=bg, corner_radius=4)
            fr.pack(fill="x", pady=1)

            ctk.CTkLabel(fr, text=str(i + 1), width=52, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="center").pack(
                         side="left", padx=2)
            ctk.CTkLabel(fr, text=row["name"], width=230, font=FONT_BODY,
                         text_color=COLOR_TEXT, anchor="w").pack(
                         side="left", padx=4)

            if self._viva_mode:
                # Project / Internship: Documentation, Presentation & Viva, Level of Work
                doc_var   = ctk.StringVar(value=str(row["assignment"]))
                pres_var  = ctk.StringVar(value=str(row["attendance"]))
                lvl_var   = ctk.StringVar(value=str(row["examination"]))
                total_var = ctk.StringVar(value=str(row["total"]))

                entry_dict = {
                    "student_id": row["student_id"],
                    "name":       row["name"],
                    "doc_var":    doc_var,
                    "pres_var":   pres_var,
                    "lvl_var":    lvl_var,
                    "total_var":  total_var,
                }

                def _make_tracer(ed=entry_dict):
                    def _trace(*_):
                        self._update_total(ed)
                    return _trace

                tracer = _make_tracer()
                for var, width in [(doc_var, 150), (pres_var, 150), (lvl_var, 150)]:
                    ent = ctk.CTkEntry(
                        fr, textvariable=var, width=width, font=FONT_BODY,
                        fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER,
                        justify="center",
                    )
                    ent.pack(side="left", padx=4, pady=3)
                    var.trace_add("write", tracer)

                ctk.CTkLabel(
                    fr, textvariable=total_var, width=90,
                    font=("Segoe UI", 11, "bold"),
                    text_color=COLOR_ACCENT2, anchor="center",
                ).pack(side="left", padx=4)

            elif single_assess:
                assess_var = ctk.StringVar(value=str(row["examination"]))
                entry_dict = {
                    "student_id":  row["student_id"],
                    "name":        row["name"],
                    "assess_var":  assess_var,
                }
                ctk.CTkEntry(
                    fr, textvariable=assess_var, width=400, font=FONT_BODY,
                    fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER,
                    justify="center",
                ).pack(side="left", padx=4, pady=3)
            else:
                a_var     = ctk.StringVar(value=str(row["assignment"]))
                t_var     = ctk.StringVar(value=str(row["attendance"]))
                e_var     = ctk.StringVar(value=str(row["examination"]))
                total_var = ctk.StringVar(value=str(row["total"]))

                entry_dict = {
                    "student_id": row["student_id"],
                    "name":       row["name"],
                    "assign_var": a_var,
                    "attend_var": t_var,
                    "exam_var":   e_var,
                    "total_var":  total_var,
                }

                def _make_tracer(ed=entry_dict):
                    def _trace(*_):
                        self._update_total(ed)
                    return _trace

                tracer = _make_tracer()
                for var, width in [(a_var, 130), (t_var, 130), (e_var, 140)]:
                    ent = ctk.CTkEntry(
                        fr, textvariable=var, width=width, font=FONT_BODY,
                        fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER,
                        justify="center",
                    )
                    ent.pack(side="left", padx=4, pady=3)
                    var.trace_add("write", tracer)

                ctk.CTkLabel(
                    fr, textvariable=total_var, width=90,
                    font=("Segoe UI", 11, "bold"),
                    text_color=COLOR_ACCENT2, anchor="center",
                ).pack(side="left", padx=4)

            self._entry_rows.append(entry_dict)

    def _update_total(self, ed: Dict) -> None:
        try:
            if self._viva_mode:
                total = (int(ed["doc_var"].get() or 0)
                         + int(ed["pres_var"].get() or 0)
                         + int(ed["lvl_var"].get() or 0))
            else:
                total = (int(ed["assign_var"].get() or 0)
                         + int(ed["attend_var"].get() or 0)
                         + int(ed["exam_var"].get() or 0))
            ed["total_var"].set(str(total))
        except ValueError:
            ed["total_var"].set("?")

    # ── Actions ───────────────────────────────────────────────────────────

    def _save_all(self) -> None:
        if not self._entry_rows:
            self._app.notify("Load students first.", "warning")
            return
        if not self._current_course:
            self._app.notify("No subject selected.", "warning")
            return
        saved = 0
        errors: List[str] = []
        single_assess = me.is_single_assessment(self._current_course)
        cfg = me.get_marks_config(self._current_course)
        vm  = me._VIVA_MARKS

        for er in self._entry_rows:
            try:
                if self._viva_mode:
                    d = int(er["doc_var"].get() or 0)
                    p = int(er["pres_var"].get() or 0)
                    l = int(er["lvl_var"].get() or 0)
                    if not (0 <= d <= vm["documentation"]
                            and 0 <= p <= vm["presentation_viva"]
                            and 0 <= l <= vm["level_of_work"]):
                        errors.append(
                            f"{er['name']}: out of range "
                            f"(Doc≤{vm['documentation']}, Viva≤{vm['presentation_viva']}, "
                            f"Level≤{vm['level_of_work']})"
                        )
                        continue
                    db.upsert_mark(er["student_id"], self._current_course, self._current_sem_num, d, p, l)
                elif single_assess:
                    e = int(er["assess_var"].get() or 0)
                    if not (0 <= e <= 100):
                        errors.append(f"{er['name']}: out of range (0–100)")
                        continue
                    db.upsert_mark(er["student_id"], self._current_course, self._current_sem_num, 0, 0, e)
                else:
                    a = int(er["assign_var"].get() or 0)
                    t = int(er["attend_var"].get() or 0)
                    e = int(er["exam_var"].get() or 0)
                    if not (0 <= a <= cfg["assignment"]
                            and 0 <= t <= cfg["attendance"]
                            and 0 <= e <= cfg["examination"]):
                        errors.append(
                            f"{er['name']}: out of range "
                            f"(A≤{cfg['assignment']}, T≤{cfg['attendance']}, E≤{cfg['examination']})"
                        )
                        continue
                    db.upsert_mark(er["student_id"], self._current_course, self._current_sem_num, a, t, e)
                saved += 1
            except (ValueError, Exception) as exc:
                errors.append(f"{er['name']}: {exc}")

        kind = "success" if not errors else "warning"
        msg  = f"Saved {saved} mark(s)."
        if errors:
            msg += f"  {len(errors)} error(s): {errors[0]}"
        self._app.notify(msg, kind)
        if saved:
            self._load_students()

    def _export(self) -> None:
        if not self._current_course:
            self._app.notify("Load students first, then export.", "warning")
            return
        if not self._current_batch:
            self._app.notify("Please select a specific batch before exporting.", "warning")
            return
        table = me.syllabus_for_batch(self._current_batch)
        subj = me.get_subject(self._current_course, table)
        if not subj:
            self._app.notify("Subject not found in syllabus.", "error")
            return
        sem_num = self._current_sem_num
        if sem_num is None:
            self._app.notify("Cannot map semester to a number.", "error")
            return
        rows = db.get_marks_for_subject(
            self._current_course,
            semester=str(sem_num),
            batch=self._current_batch,
            history_mode=self._current_hist,
        )
        if not rows:
            self._app.notify("No students to export.", "warning")
            return

        if self._viva_mode:
            # Project / Internship → show signer dialog then generate viva sheet
            dlg = VivaExportDialog(
                self,
                subject_name=subj["subject_name"],
                course_code=self._current_course,
            )
            self.wait_window(dlg)
            if not dlg.result:
                return
            try:
                path = me.generate_viva_sheet(
                    course_code=self._current_course,
                    subject_name=subj["subject_name"],
                    semester_num=sem_num,
                    batch=self._current_batch,
                    students=rows,
                    subject_teacher_name=dlg.result["teacher_name"],
                    subject_expert_name=dlg.result["expert_name"],
                )
                self._app.notify(
                    f"Practical sheet exported: {os.path.basename(path)}", "success"
                )
                open_file(path)
            except Exception as exc:
                logger.exception("Viva export failed: %s", exc)
                self._app.notify(f"Export failed: {exc}", "error")
        else:
            try:
                path = me.generate_marks_sheet(
                    course_code=self._current_course,
                    subject_name=subj["subject_name"],
                    semester_num=sem_num,
                    batch=self._current_batch,
                    students=rows,
                )
                self._app.notify(f"Exported: {os.path.basename(path)}", "success")
            except Exception as exc:
                logger.exception("Export failed: %s", exc)
                self._app.notify(f"Export failed: {exc}", "error")

    def _import(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Filled Marks Sheet",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not path:
            return
        ok, msg, _ = mi.import_marks_from_excel(path)
        self._app.notify(msg, "success" if ok else "error")
        if ok and self._current_course:
            self._load_students()

    def _print_exam_sheet(self) -> None:
        """Open dialog and generate a print-ready A4 exam sheet DOCX."""
        if not self._current_course:
            self._app.notify("Load students first, then generate exam sheet.", "warning")
            return
        if not self._current_batch:
            self._app.notify("Please select a specific batch before generating.", "warning")
            return
        if not self._entry_rows:
            self._app.notify("No students loaded. Click 'Load Students' first.", "warning")
            return

        table  = me.syllabus_for_batch(self._current_batch)
        subj   = me.get_subject(self._current_course, table)
        subject_name = subj["subject_name"] if subj else self._current_course

        # Infer program from loaded students
        rows = db.get_marks_for_subject(
            self._current_course,
            semester=str(self._current_sem_num) if self._current_sem_num else "",
            batch=self._current_batch,
            history_mode=self._current_hist,
        )
        program = ""
        if rows:
            stu = db.get_student(str(rows[0]["student_id"]))
            if stu:
                program = stu.get("program", "")

        subject_label = f"{self._current_course} – {subject_name}"
        dlg = ExamSheetDialog(
            self,
            semester_text=self._current_sem_text,
            program=program,
            subject_label=subject_label,
            course_code=self._current_course,
        )
        self.wait_window(dlg)
        if not dlg.result:
            return

        r = dlg.result
        students = [
            {"name": er["name"], "student_id": er["student_id"]}
            for er in self._entry_rows
        ]

        try:
            path = ese.generate_exam_sheet(
                exam_type=r["exam_type"],
                subject_name=subject_name,
                course_code=r["course_code"],
                semester_text=r["semester_text"],
                program=r["program"],
                batch=self._current_batch,
                students=students,
                full_marks=r["full_marks"],
                date_of_exam=r["date_of_exam"],
                academic_year=r["academic_year"],
            )
            self._app.notify(
                f"Exam sheet generated: {os.path.basename(path)}", "success"
            )
            open_file(path)
        except Exception as exc:
            logger.exception("Exam sheet generation failed: %s", exc)
            self._app.notify(f"Generation failed: {exc}", "error")

    def _gen_viva_attend(self) -> None:
        """Generate a combined Practical Marks + Attendance register workbook."""
        if not self._current_course:
            self._app.notify("Load students first, then generate the sheet.", "warning")
            return
        if not self._current_batch:
            self._app.notify("Please select a specific batch before generating.", "warning")
            return
        if not self._entry_rows:
            self._app.notify("No students loaded. Click 'Load Students' first.", "warning")
            return

        table = me.syllabus_for_batch(self._current_batch)
        subj  = me.get_subject(self._current_course, table)
        subject_name = subj["subject_name"] if subj else self._current_course

        sem_num = self._current_sem_num
        if sem_num is None:
            self._app.notify("Cannot map semester to a number.", "error")
            return

        rows = db.get_marks_for_subject(
            self._current_course,
            semester=str(sem_num),
            batch=self._current_batch,
            history_mode=self._current_hist,
        )
        if not rows:
            self._app.notify("No students to export.", "warning")
            return

        dlg = VivaExportDialog(
            self,
            subject_name=subject_name,
            course_code=self._current_course,
        )
        self.wait_window(dlg)
        if not dlg.result:
            return

        try:
            path = me.generate_viva_attend_sheet(
                course_code=self._current_course,
                subject_name=subject_name,
                semester_num=sem_num,
                batch=self._current_batch,
                students=rows,
                is_project=self._viva_mode,
                subject_teacher_name=dlg.result["teacher_name"],
                subject_expert_name=dlg.result["expert_name"],
            )
            self._app.notify(
                f"Viva & Attend sheet generated: {os.path.basename(path)}", "success"
            )
            open_file(path)
        except Exception as exc:
            logger.exception("Viva+Attend generation failed: %s", exc)
            self._app.notify(f"Generation failed: {exc}", "error")

    def refresh(self) -> None:
        self._populate_semesters()


# ─────────────────────────── Sidebar ───────────────────────────────────────

class Sidebar(ctk.CTkFrame):
    NAV_ITEMS = [
        ("dashboard",  "Dashboard",   "🏠"),
        ("students",   "Students",    "👥"),
        ("marks",      "Marks",       "📊"),
        ("generate",   "Generate",    "📝"),
        ("import",     "Import Excel","📥"),
    ]

    def __init__(self, master, on_navigate, **kw):
        kw.setdefault("fg_color", COLOR_SIDEBAR)
        kw.setdefault("width", 210)
        super().__init__(master, **kw)
        self._on_navigate = on_navigate
        self._btns: Dict[str, ctk.CTkButton] = {}
        self._build()

    def _build(self) -> None:
        # Logo area
        logo_frame = ctk.CTkFrame(self, fg_color="transparent")
        logo_frame.pack(fill="x", pady=(20, 10))
        ctk.CTkLabel(logo_frame, text="🎓", font=("Segoe UI", 36)).pack()
        ctk.CTkLabel(logo_frame, text="DocuGen", font=("Segoe UI", 16, "bold"),
                     text_color=COLOR_ACCENT).pack()
        ctk.CTkLabel(logo_frame, text="Student Automation", font=FONT_SMALL,
                     text_color=COLOR_SUBTEXT).pack()

        Separator(self).pack(fill="x", padx=16, pady=12)

        for key, label, icon in self.NAV_ITEMS:
            btn = ctk.CTkButton(
                self,
                text=f"  {icon}  {label}",
                anchor="w",
                font=FONT_BODY,
                fg_color="transparent",
                text_color=COLOR_SUBTEXT,
                hover_color=COLOR_HOVER,
                corner_radius=8,
                height=42,
                command=lambda k=key: self._on_navigate(k),
            )
            btn.pack(fill="x", padx=10, pady=2)
            self._btns[key] = btn

        # Bottom: version
        ctk.CTkLabel(self, text=f"v{APP_VERSION}", font=FONT_SMALL,
                     text_color=COLOR_BORDER).pack(side="bottom", pady=12)

    def set_active(self, key: str) -> None:
        for k, btn in self._btns.items():
            if k == key:
                btn.configure(fg_color=COLOR_HOVER, text_color=COLOR_TEXT)
            else:
                btn.configure(fg_color="transparent", text_color=COLOR_SUBTEXT)


# ─────────────────────────── Main Application ──────────────────────────────

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry(WINDOW_SIZE)
        self.minsize(*MIN_SIZE)
        self.configure(fg_color=COLOR_BG)
        db.init_db()
        db.init_marks_db()
        self._build()
        self.nav("dashboard")

    def _build(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # Top bar
        topbar = ctk.CTkFrame(self, fg_color=COLOR_SIDEBAR, height=52, corner_radius=0)
        topbar.grid(row=0, column=0, columnspan=2, sticky="ew")
        topbar.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(topbar, text=APP_TITLE, font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).grid(row=0, column=0, padx=20, pady=10)
        self._notif = NotificationBar(topbar)
        self._notif.grid(row=0, column=1, padx=20, sticky="ew")

        # Sidebar
        self._sidebar = Sidebar(self, on_navigate=self.nav)
        self._sidebar.grid(row=1, column=0, sticky="nsew")

        # Main content area
        self._content = ctk.CTkFrame(self, fg_color="transparent")
        self._content.grid(row=1, column=1, sticky="nsew", padx=20, pady=20)
        self._content.grid_rowconfigure(0, weight=1)
        self._content.grid_columnconfigure(0, weight=1)

        # Build panels
        self.dashboard      = DashboardPanel(self._content, self)
        self.students_panel = StudentsPanel(self._content, self)
        self.marks_panel    = MarksPanel(self._content, self)
        self.import_panel   = ImportPanel(self._content, self)
        self.generate_panel = GeneratePanel(self._content, self)

        self._panels = {
            "dashboard": self.dashboard,
            "students":  self.students_panel,
            "marks":     self.marks_panel,
            "generate":  self.generate_panel,
            "import":    self.import_panel,
        }
        for p in self._panels.values():
            p.grid(row=0, column=0, sticky="nsew")

        self._active = ""

    def nav(self, key: str) -> None:
        if self._active == key:
            return
        self._active = key
        for k, panel in self._panels.items():
            if k == key:
                panel.tkraise()

        self._sidebar.set_active(key)
        if key == "dashboard":
            self.dashboard.refresh()
        elif key == "students":
            self.students_panel.refresh()
        elif key == "marks":
            self.marks_panel.refresh()
        elif key == "generate":
            self.generate_panel.refresh()
        elif key == "import":
            pass

    def notify(self, msg: str, kind: str = "info") -> None:
        self._notif.show(msg, kind)

    def import_excel(self) -> None:
        self.nav("import")
