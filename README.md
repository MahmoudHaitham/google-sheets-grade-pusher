# Google Sheets Grade Pusher

<p align="center">
  <img src="docs/screenshots/01-terminal-session.png" alt="Push grades to Google Sheets" width="920"/>
</p>

<p align="center">
  <strong>Push local Excel grades into a master Google Sheet by registration number — with teal cell formatting on columns F–J.</strong>
</p>

---

## Overview

Closes the grading pipeline loop:

```
Matrix → Grades Excel → This tool → Registrar Google Sheet
```

Matches **Column D (Reg #)** starting at row 3, writes up to **5 assignment grades** to **Columns F–J**, applies **light teal background** to updated cells.

---

## Architecture

```mermaid
sequenceDiagram
    participant X as grades.xlsx
    participant P as push_grades_to_sheets.py
    participant S as Sheets API
    participant G as Google Sheet tab

    X->>P: Read registration + grade columns
    P->>S: spreadsheets.values.batchUpdate
    P->>S: spreadsheets.batchUpdate (teal fill)
    S->>G: Column D match → F:J write
```

---

## Installation

```bash
git clone https://github.com/MahmoudHaitham/google-sheets-grade-pusher.git
cd google-sheets-grade-pusher
python -m pip install -r requirements.txt
```

Enable **Google Sheets API**. Target must be a **native Google Sheet** (not `.xlsx` uploaded to Drive).


### Google Cloud setup

1. Create a project in [Google Cloud Console](https://console.cloud.google.com/).
2. Enable **Google Classroom API** (and **Google Drive API** / **Google Sheets API** where noted).
3. Create **OAuth 2.0 Client ID** (Desktop app) → download JSON → save as `credentials.json`.
4. First run opens a browser for consent; tokens are cached locally (`token_sheets.json` or `token_download.json`).

> **Never commit** `credentials.json` or `token*.json`. A `credentials.json.example` template is included.

---

## Usage

```bash
# Preview without writes
python push_grades_to_sheets.py --dry-run

# Push for real
python push_grades_to_sheets.py -i classroom_assignments_grades.xlsx
```

### Configuration

```python
SPREADSHEET_ID = "..."   # From URL /d/<ID>/edit
SHEET_GID = 652396222    # gid= query param
DATA_START_ROW_1BASED = 3
REG_COL_0BASED = 3       # Column D
GRADE_START_COL_0BASED = 5  # Column F
NUM_GRADE_COLUMNS = 5
```

---

## Matching rules

- Registration numbers normalized to integer strings (`221000123.0` → `221000123`).
- Duplicate Reg # in sheet → writes to **first** row only (warning printed).
- Empty registration rows skipped.

---

## License

Internal academic tooling.
