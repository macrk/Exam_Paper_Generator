# Student Document Automation System

A professional Python desktop application for automating student document generation from customisable Word templates using student data stored in SQLite.

---

## Features

| Feature | Description |
|---|---|
| Excel Import | Import `.xlsx` files — auto-creates/updates SQLite DB |
| Student CRUD | Add, edit, delete, search, and filter students |
| Template Engine | Replace `{{placeholders}}` in any `.docx` template |
| Bulk Generation | Generate documents for multiple students at once |
| Modern UI | Dark-theme CustomTkinter GUI with sidebar navigation |

---

## Project Structure

```
Project/
├── main.py              # Entry point
├── config.py            # Paths, colours, constants
├── database.py          # SQLite operations (WAL mode, upsert)
├── excel_import.py      # pandas-based Excel → DB import
├── template_engine.py   # docxtpl document rendering
├── student_manager.py   # High-level CRUD facade
├── gui.py               # Full CustomTkinter GUI
├── utils.py             # Shared helpers
├── create_samples.py    # Generate sample Excel & templates
├── requirements.txt
│
├── data/
│   └── student.db       # SQLite database (auto-created)
├── excel/
│   └── students.xlsx    # Sample student data (10 rows)
├── templates/
│   ├── Enrollment_Certificate.docx
│   ├── Bonafide_Letter.docx
│   └── Transcript_Request.docx
└── output/              # Generated documents land here
```

---

## Requirements

- Python 3.9+
- pip packages (see `requirements.txt`)

---

## Installation

```bash
# 1. Clone / download the project
cd Project

# 2. (Recommended) create a virtual environment
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS / Linux:
source .venv/bin/activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. (Optional) generate sample data files
python create_samples.py
```

---

## Running the Application

```bash
python main.py
```

---

## Usage Guide

### 1. Import Students

- Click **Import Excel** in the sidebar.
- Click **Browse File** and select an `.xlsx` file.
- Preview the first 5 rows, then click **Import to Database**.
- Existing records (matched by `student_id`) are updated; new ones are inserted.

**Required column:** `student_id` (also accepts: `id`, `rollno`, `roll_no`)

Other recognised columns (case-insensitive, spaces normalised):

| Excel Column | DB Field |
|---|---|
| `name` / `full_name` / `student_name` | `name` |
| `faculty` | `faculty` |
| `program` / `course` | `program` |
| `semester` / `sem` | `semester` |
| `batch` / `year` | `batch` |
| `address` | `address` |
| `phone` / `mobile` / `contact` | `phone` |
| `email` | `email` |
| `dob` / `date_of_birth` / `birthdate` | `dob` |

---

### 2. Manage Students

- Navigate to **Students** in the sidebar.
- Use the search box or dropdowns to find students.
- Select a row and click **Edit** or **Delete**.
- Click **Add** to create a new record manually.

---

### 3. Generate Documents

- Navigate to **Generate** in the sidebar.
- Select one or more students in the table (Ctrl+click for multiple).
- Choose a template from the dropdown.
- Click **Generate Document(s)**.
- Files are saved to the `output/` folder as `TemplateName_FirstName_LastName_ID.docx`.

---

### 4. Create Custom Templates

1. Open Microsoft Word and design your document.
2. Insert placeholders using double braces: `{{student_id}}`, `{{name}}`, etc.
3. Save the file as `.docx` inside the `templates/` folder.
4. Restart the app or click **Refresh Templates** — your template appears automatically.

**Available placeholders:**

```
{{student_id}}  {{name}}      {{faculty}}   {{program}}
{{semester}}    {{batch}}     {{address}}   {{phone}}
{{email}}       {{dob}}
```

---

## Database

The app uses **SQLite** (`data/student.db`) with WAL journaling for concurrent safety.

- Schema is created automatically on first run.
- Duplicate prevention: each `student_id` is unique.
- All app changes (add/edit/delete/import) are committed immediately.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError` | Run `pip install -r requirements.txt` |
| Excel import skips rows | Ensure `student_id` column exists and cells are not empty |
| Templates not appearing | Place `.docx` files in the `templates/` folder |
| Generated file is blank | Check that placeholder names match exactly (case-sensitive) |
