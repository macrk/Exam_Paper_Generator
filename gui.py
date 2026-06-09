"""
gui.py - Main application GUI built with CustomTkinter
"""
import logging
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import List, Dict, Optional, Any
import customtkinter as ctk

logger = logging.getLogger(__name__)

import database as db
import excel_import as ei
import template_engine as te
import student_manager as sm
import marks_engine as me
import marks_import as mi
import exam_sheet_engine as ese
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

        self._entries: Dict[str, ctk.CTkEntry] = {}
        for idx, field in enumerate(STUDENT_FIELDS):
            label = FIELD_LABELS.get(field, field)
            ctk.CTkLabel(form, text=label, font=FONT_BODY,
                         text_color=COLOR_SUBTEXT, anchor="w").grid(
                row=idx, column=0, padx=(16, 8), pady=5, sticky="w")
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
            ("Academic Year", "_academic_year",  "entry",  "2082"),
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
            self._tree.insert("", "end",
                              iid=str(s["student_id"]),
                              values=[s.get(c[0], "") for c in self.COLS],
                              tags=(tag,))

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
        self._build()

    def _build(self) -> None:
        SectionTitle(self, "Dashboard").pack(anchor="w", padx=4, pady=(0, 16))
        stats_row = ctk.CTkFrame(self, fg_color="transparent")
        stats_row.pack(fill="x", pady=(0, 20))
        stats_row.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self._stat_cards: Dict[str, ctk.CTkLabel] = {}
        for col, (label, key, icon, color) in enumerate([
            ("Total Students", "students", "👥", COLOR_ACCENT),
            ("Templates",      "templates", "📄", COLOR_ACCENT2),
            ("Generated Docs", "generated", "✅", COLOR_WARNING),
            ("Output Folder",  "output",    "📁", COLOR_DANGER),
        ]):
            card = CardFrame(stats_row)
            card.grid(row=0, column=col, padx=8, sticky="nsew")
            ctk.CTkLabel(card, text=icon, font=("Segoe UI", 28),
                         text_color=color).pack(pady=(14, 2))
            val = ctk.CTkLabel(card, text="–", font=("Segoe UI", 26, "bold"),
                               text_color=color)
            val.pack()
            ctk.CTkLabel(card, text=label, font=FONT_SMALL,
                         text_color=COLOR_SUBTEXT).pack(pady=(2, 14))
            self._stat_cards[key] = val

        # Quick actions
        ctk.CTkLabel(self, text="Quick Actions", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).pack(anchor="w", padx=4, pady=(0, 10))
        qa = ctk.CTkFrame(self, fg_color="transparent")
        qa.pack(fill="x")

        actions = [
            ("Import Excel",     "📥", COLOR_ACCENT,  self._app.import_excel),
            ("Manage Students",  "👤", COLOR_ACCENT2, lambda: self._app.nav("students")),
            ("Generate Document","📝", COLOR_WARNING,  lambda: self._app.nav("generate")),
            ("Open Output Folder","📂",COLOR_DANGER,   lambda: open_folder(OUTPUT_DIR)),
        ]
        for i, (label, icon, color, cmd) in enumerate(actions):
            b = IconButton(qa, text=label, icon=icon,
                           fg_color=color, hover_color=color,
                           font=("Segoe UI", 12, "bold"),
                           width=200, height=50,
                           command=cmd)
            b.grid(row=0, column=i, padx=8, pady=4)
            qa.grid_columnconfigure(i, weight=1)

    def refresh(self) -> None:
        try:
            self._stat_cards["students"].configure(text=str(db.get_student_count()))
            templates = te.list_templates()
            self._stat_cards["templates"].configure(text=str(len(templates)))
            outputs = [f for f in os.listdir(OUTPUT_DIR)
                       if f.lower().endswith(".docx")] if os.path.isdir(OUTPUT_DIR) else []
            self._stat_cards["generated"].configure(text=str(len(outputs)))
            self._stat_cards["output"].configure(text=OUTPUT_DIR.split(os.sep)[-1])
        except Exception:
            pass


class StudentsPanel(ctk.CTkFrame):
    def __init__(self, master, app, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._current_students: List[Dict] = []
        self._active_filter: Dict = {}
        self._build()

    def _build(self) -> None:
        # ── Top bar ──
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", pady=(0, 10))
        SectionTitle(top, "Student Management").pack(side="left")

        btn_area = ctk.CTkFrame(top, fg_color="transparent")
        btn_area.pack(side="right")
        for text, icon, color, cmd in [
            ("Add",               "➕", COLOR_ACCENT2, self._add),
            ("Edit",              "✏️",  COLOR_ACCENT,  self._edit),
            ("Delete",            "🗑️",  COLOR_DANGER,  self._delete),
            ("Refresh",           "🔄", COLOR_SUBTEXT, self.refresh),
            ("Download Template", "⬇️",  COLOR_ACCENT,  self._export_template),
            ("Import Data",       "📥", COLOR_ACCENT2, self._import_data),
        ]:
            IconButton(btn_area, text=text, icon=icon,
                       fg_color=color, hover_color=color,
                       width=140, command=cmd).pack(side="left", padx=4)

        # ── Search / Filter row ──
        sf = CardFrame(self)
        sf.pack(fill="x", pady=(0, 10))
        row = ctk.CTkFrame(sf, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=10)

        self._search_var = ctk.StringVar()
        se = ctk.CTkEntry(row, textvariable=self._search_var,
                          placeholder_text="🔍  Search by name, ID, email…",
                          width=280, font=FONT_BODY,
                          fg_color=COLOR_ENTRY_BG, border_color=COLOR_BORDER)
        se.pack(side="left", padx=(0, 12))
        self._search_var.trace_add("write", lambda *_: self._do_search())

        for label, attr in [("Faculty", "_f_fac"), ("Program", "_f_prog"),
                            ("Semester", "_f_sem"), ("Batch", "_f_bat")]:
            var = ctk.StringVar(value="All")
            setattr(self, attr + "_var", var)
            cb = ctk.CTkComboBox(row, variable=var, values=["All"],
                                 width=130, font=FONT_BODY,
                                 fg_color=COLOR_ENTRY_BG,
                                 button_color=COLOR_ACCENT,
                                 dropdown_fg_color=COLOR_CARD,
                                 command=lambda *_: self._do_filter())
            setattr(self, attr, cb)
            ctk.CTkLabel(row, text=label, font=FONT_SMALL,
                         text_color=COLOR_SUBTEXT).pack(side="left")
            cb.pack(side="left", padx=(2, 10))

        IconButton(row, text="Clear", icon="✕",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   width=80, command=self._clear_filters).pack(side="left")

        # ── Table ──
        self._table = StudentTable(self, on_select=self._on_select)
        self._table.pack(fill="both", expand=True)

        # ── Status bar ──
        self._status = ctk.CTkLabel(self, text="", font=FONT_SMALL,
                                    text_color=COLOR_SUBTEXT, anchor="w")
        self._status.pack(anchor="w", padx=4, pady=4)

    def refresh(self) -> None:
        students = sm.get_all()
        self._current_students = students
        self._table.load(students)
        self._status.configure(text=f"{len(students)} student(s)")
        self._refresh_filter_options()

    def _refresh_filter_options(self) -> None:
        for col, attr in [("faculty", "_f_fac"), ("program", "_f_prog"),
                          ("semester", "_f_sem"), ("batch", "_f_bat")]:
            vals = ["All"] + sm.distinct_values(col)
            cb = getattr(self, attr)
            cb.configure(values=vals)

    def _do_search(self) -> None:
        q = self._search_var.get().strip()
        if q:
            students = sm.search(q)
        else:
            students = sm.get_all()
        self._current_students = students
        self._table.load(students)
        self._status.configure(text=f"{len(students)} student(s)")

    def _do_filter(self) -> None:
        fac  = self._f_fac_var.get() if self._f_fac_var.get() != "All" else ""
        prog = self._f_prog_var.get() if self._f_prog_var.get() != "All" else ""
        sem  = self._f_sem_var.get() if self._f_sem_var.get() != "All" else ""
        bat  = self._f_bat_var.get() if self._f_bat_var.get() != "All" else ""
        students = sm.filter_by(fac, prog, sem, bat)
        self._current_students = students
        self._table.load(students)
        self._status.configure(text=f"{len(students)} student(s)")

    def _clear_filters(self) -> None:
        self._search_var.set("")
        for attr in ("_f_fac_var", "_f_prog_var", "_f_sem_var", "_f_bat_var"):
            getattr(self, attr).set("All")
        self.refresh()

    def _on_select(self, ids: List[str]) -> None:
        pass  # used by generate panel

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


class GeneratePanel(ctk.CTkFrame):
    def __init__(self, master, app, students_panel, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._app = app
        self._students_panel = students_panel
        self._build()

    def _build(self) -> None:
        SectionTitle(self, "Generate Documents").pack(anchor="w", padx=4, pady=(0, 16))

        content = ctk.CTkFrame(self, fg_color="transparent")
        content.pack(fill="both", expand=True)
        content.grid_columnconfigure(0, weight=3)
        content.grid_columnconfigure(1, weight=2)
        content.grid_rowconfigure(0, weight=1)

        # ── Left: student selector ──
        left = CardFrame(content)
        left.grid(row=0, column=0, padx=(0, 8), sticky="nsew")
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)

        hdr = ctk.CTkFrame(left, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=12, pady=10)
        ctk.CTkLabel(hdr, text="Select Students", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).pack(side="left")
        IconButton(hdr, text="All", icon="☑",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   width=80,
                   command=lambda: self._students_panel._table.select_all()
                   ).pack(side="right", padx=(4, 0))
        IconButton(hdr, text="None", icon="☐",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   width=80,
                   command=lambda: self._students_panel._table.deselect_all()
                   ).pack(side="right")

        self._gen_table = StudentTable(left)
        self._gen_table.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))

        # ── Right: template & options ──
        right = ctk.CTkFrame(content, fg_color="transparent")
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_rowconfigure(2, weight=1)

        tpl_card = CardFrame(right)
        tpl_card.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(tpl_card, text="Template", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).pack(anchor="w", padx=14, pady=(12, 4))

        self._tpl_var = ctk.StringVar()
        self._tpl_combo = ctk.CTkComboBox(
            tpl_card, variable=self._tpl_var, values=["No templates found"],
            width=300, font=FONT_BODY,
            fg_color=COLOR_ENTRY_BG, button_color=COLOR_ACCENT,
            dropdown_fg_color=COLOR_CARD,
            command=self._on_template_change,
        )
        self._tpl_combo.pack(padx=14, pady=(0, 8))
        IconButton(tpl_card, text="Refresh Templates", icon="🔄",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   width=200, command=self._refresh_templates
                   ).pack(padx=14, pady=(0, 12))

        # Placeholders preview
        ph_card = CardFrame(right)
        ph_card.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(ph_card, text="Template Placeholders", font=FONT_SUBHEAD,
                     text_color=COLOR_TEXT).pack(anchor="w", padx=14, pady=(12, 4))
        self._ph_box = ctk.CTkTextbox(ph_card, height=110, font=FONT_MONO,
                                      fg_color=COLOR_ENTRY_BG,
                                      text_color=COLOR_ACCENT2,
                                      state="disabled")
        self._ph_box.pack(fill="x", padx=14, pady=(0, 12))

        # Progress & generate
        ctrl_card = CardFrame(right)
        ctrl_card.pack(fill="x")
        self._progress = ctk.CTkProgressBar(ctrl_card, width=300,
                                            progress_color=COLOR_ACCENT2)
        self._progress.pack(padx=14, pady=(14, 6))
        self._progress.set(0)
        self._prog_label = ctk.CTkLabel(ctrl_card, text="", font=FONT_SMALL,
                                        text_color=COLOR_SUBTEXT)
        self._prog_label.pack(pady=(0, 8))

        btn_row = ctk.CTkFrame(ctrl_card, fg_color="transparent")
        btn_row.pack(pady=(0, 14))
        self._gen_btn = IconButton(
            btn_row, text="Generate Document(s)", icon="🚀",
            fg_color=COLOR_ACCENT, hover_color="#3a75e0",
            font=("Segoe UI", 13, "bold"), width=240, height=46,
            command=self._generate,
        )
        self._gen_btn.pack(side="left", padx=8)
        IconButton(btn_row, text="Open Output", icon="📂",
                   fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
                   width=130, height=46,
                   command=lambda: open_folder(OUTPUT_DIR)
                   ).pack(side="left")

        self._refresh_templates()

    def _refresh_templates(self) -> None:
        templates = te.list_templates()
        if templates:
            self._tpl_combo.configure(values=templates)
            self._tpl_var.set(templates[0])
            self._on_template_change(templates[0])
        else:
            self._tpl_combo.configure(values=["No templates found"])
            self._tpl_var.set("No templates found")
            self._show_placeholders([])

    def _on_template_change(self, value: str = "") -> None:
        name = value or self._tpl_var.get()
        if name and name != "No templates found":
            placeholders = te.get_template_placeholders(name)
            self._show_placeholders(placeholders)

    def _show_placeholders(self, placeholders: List[str]) -> None:
        self._ph_box.configure(state="normal")
        self._ph_box.delete("1.0", "end")
        if placeholders:
            self._ph_box.insert("end", "  ".join(f"{{{{{p}}}}}" for p in placeholders))
        else:
            self._ph_box.insert("end", "No placeholders detected.")
        self._ph_box.configure(state="disabled")

    def refresh_students(self) -> None:
        students = sm.get_all()
        self._gen_table.load(students)

    def _generate(self) -> None:
        template = self._tpl_var.get()
        if not template or template == "No templates found":
            self._app.notify("Please select a valid template.", "warning")
            return

        selected = self._students_panel.get_selected_students()
        if not selected:
            # fall back to all students shown in gen panel
            selected = sm.get_all()
        if not selected:
            self._app.notify("No students found to generate documents for.", "warning")
            return

        self._gen_btn.configure(state="disabled", text="Generating…")
        self._progress.set(0)

        def _worker():
            results = te.generate_bulk(
                template, selected,
                progress_callback=self._on_progress,
            )
            self.after(0, self._on_complete, results)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress(self, done: int, total: int) -> None:
        self.after(0, lambda: (
            self._progress.set(done / total),
            self._prog_label.configure(text=f"{done} / {total}"),
        ))

    def _on_complete(self, results: list) -> None:
        ok  = sum(1 for _, s, _ in results if s)
        err = len(results) - ok
        self._gen_btn.configure(state="normal", text="🚀  Generate Document(s)")
        self._progress.set(1)
        msg = f"Generated {ok} document(s)"
        if err:
            msg += f", {err} failed."
            self._app.notify(msg, "warning")
        else:
            self._app.notify(msg + ".", "success")
        self._app.dashboard.refresh()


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
        self._sem_num_map: Dict[str, int] = {}  # "2nd Sem" → 2
        self._current_course    = ""
        self._current_sem_text  = ""
        self._current_batch     = ""
        self._current_hist      = False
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

        # Action buttons
        br = ctk.CTkFrame(self, fg_color="transparent")
        br.pack(pady=10)

        self._save_btn = IconButton(
            br, text="Save All Marks", icon="💾",
            fg_color=COLOR_ACCENT2, hover_color="#2db38a",
            font=("Segoe UI", 12, "bold"), width=180, height=44,
            command=self._save_all,
        )
        self._save_btn.pack(side="left", padx=6)

        self._export_btn = IconButton(
            br, text="Export to Excel", icon="📤",
            fg_color=COLOR_ACCENT, hover_color="#3a75e0",
            width=160, height=44, command=self._export,
        )
        self._export_btn.pack(side="left", padx=6)

        IconButton(
            br, text="Import from Excel", icon="📥",
            fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
            width=170, height=44, command=self._import,
        ).pack(side="left", padx=6)

        IconButton(
            br, text="Open Output", icon="📂",
            fg_color=COLOR_CARD, hover_color=COLOR_HOVER,
            width=130, height=44,
            command=lambda: open_folder(OUTPUT_DIR),
        ).pack(side="left", padx=6)

        IconButton(
            br, text="Print Exam Sheet", icon="🖨",
            fg_color="#7c3aed", hover_color="#6d28d9",
            font=("Segoe UI", 12, "bold"), width=180, height=44,
            command=self._print_exam_sheet,
        ).pack(side="left", padx=6)

    # ── Header rebuild ────────────────────────────────────────────────────

    def _rebuild_header(self, single_assess: bool, cfg: dict = None) -> None:
        if cfg is None:
            cfg = me._DEFAULT_MARKS
        for w in self._hdr_frame.winfo_children():
            w.destroy()
        cols = [("S.No", 52), ("Student Name", 230)]
        if single_assess:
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
            labels = [me.sem_num_to_text(n) for n in nums]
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
        """Populate batch dropdown — all batches in history mode, else only current-semester ones."""
        if self._hist_var.get():
            batches = sorted({s["batch"] for s in db.get_all_students() if s.get("batch")})
        else:
            sem_text = me.sem_num_to_text(sem_num)
            all_stu  = db.filter_students(semester=sem_text)
            batches  = sorted({s["batch"] for s in all_stu if s.get("batch")})
        self._batch_combo.configure(values=["All"] + batches)
        self._batch_var.set("All")

    def _on_hist_change(self) -> None:
        """Re-populate the batch list when the history checkbox is toggled."""
        sem_num = self._sem_num_map.get(self._sem_var.get())
        if sem_num is not None:
            self._refresh_batch_list(sem_num)

    # ── Load students ─────────────────────────────────────────────────────

    def _load_students(self) -> None:
        course_code = self._subj_map.get(self._subj_var.get())
        if not course_code:
            self._app.notify("Select a valid subject first.", "warning")
            return
        sem_text  = self._sem_var.get()
        batch     = self._batch_var.get()
        hist_mode = self._hist_var.get()
        if batch == "All":
            self._app.notify("Please select a specific batch before loading.", "warning")
            return
        rows = db.get_marks_for_subject(
            course_code, semester=sem_text, batch=batch, history_mode=hist_mode
        )
        self._current_course   = course_code
        self._current_sem_text = sem_text
        self._current_batch    = batch
        self._current_hist     = hist_mode
        self._render_rows(rows)
        hist_note = "  [history]" if hist_mode else ""
        self._status_var.set(
            f"{len(rows)} student(s) loaded  |  subject: {course_code}  |  "
            f"semester: {sem_text}" + (f"  |  batch: {batch}" if batch else "") + hist_note
        )

    def _render_rows(self, rows: List[Dict]) -> None:
        for w in self._scroll.winfo_children():
            w.destroy()
        self._entry_rows.clear()

        single_assess = me.is_single_assessment(self._current_course)
        cfg = me.get_marks_config(self._current_course)
        self._rebuild_header(single_assess, cfg)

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

            if single_assess:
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

        for er in self._entry_rows:
            try:
                if single_assess:
                    e = int(er["assess_var"].get() or 0)
                    if not (0 <= e <= 100):
                        errors.append(f"{er['name']}: out of range (0–100)")
                        continue
                    db.upsert_mark(er["student_id"], self._current_course, 0, 0, e)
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
                    db.upsert_mark(er["student_id"], self._current_course, a, t, e)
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
        sem_num = me.sem_text_to_num(self._current_sem_text)
        if sem_num is None:
            self._app.notify("Cannot map semester to a number.", "error")
            return
        rows = db.get_marks_for_subject(
            self._current_course,
            semester=self._current_sem_text,
            batch=self._current_batch,
            history_mode=self._current_hist,
        )
        if not rows:
            self._app.notify("No students to export.", "warning")
            return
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
            semester=self._current_sem_text,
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
        self.generate_panel = GeneratePanel(self._content, self, self.students_panel)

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
            self.generate_panel.refresh_students()
            self.generate_panel._refresh_templates()
        elif key == "import":
            pass

    def notify(self, msg: str, kind: str = "info") -> None:
        self._notif.show(msg, kind)

    def import_excel(self) -> None:
        self.nav("import")
