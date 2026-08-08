"""
Push assignment grades from local Excel into a Google Sheet by registration number.

Matches Column D (Reg #) starting at row 3, writes up to 5 grades to Columns F–J,
then applies a teal background to those grade cells.

Requires: Google Sheets API enabled for the same Cloud project as credentials.json,
and OAuth consent including spreadsheets scope (browser opens on first run).

The target file must be a native Google Sheet (not an .xlsx stored in Drive).
If the API returns "not supported for this document", use File → Save as Google Sheets
and put the new spreadsheet ID in SPREADSHEET_ID.
"""

from __future__ import annotations

import argparse
import os
import sys
from collections import defaultdict

import pandas as pd
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

CREDENTIALS_FILE = "credentials.json"
TOKEN_FILE = "token_sheets.json"

SPREADSHEET_ID = "1hMOQkveb6L0HlOrZ_s594wAO7WZjU1XEeAxflKGhawQ"
SHEET_GID = 652396222

DEFAULT_GRADES_XLSX = "classroom_assignments_grades.xlsx"
DEFAULT_GRADES_SHEET = "Assignment name and grade"

# Column D = index 3, F–J = 5..9 (0-based)
DATA_START_ROW_1BASED = 3
REG_COL_0BASED = 3
GRADE_START_COL_0BASED = 5
NUM_GRADE_COLUMNS = 5
MAX_SCAN_ROWS = 5000

# Light teal fill (RGB 0–1) for grade cells
TEAL_BACKGROUND = {"red": 0.56, "green": 0.82, "blue": 0.78}

REG_HEADER_NAMES = (
    "Registration number",
    "Reg #",
    "Reg number",
    "Registration No",
    "Student ID",
)


def norm_reg(v) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    s = str(v).strip()
    if not s or s.lower() == "nan":
        return None
    try:
        return str(int(float(s)))
    except ValueError:
        return s


def get_sheets_service():
    creds = None
    if os.path.isfile(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
    if not creds or not creds.valid:
        if not os.path.isfile(CREDENTIALS_FILE):
            print(
                f"Missing {CREDENTIALS_FILE}. Use the same OAuth client as Classroom.",
                file=sys.stderr,
            )
            sys.exit(1)
        flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
        creds = flow.run_local_server(port=0)
        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())
    return build("sheets", "v4", credentials=creds, cache_discovery=False)


def sheet_title_for_gid(service, spreadsheet_id: str, sheet_gid: int) -> str:
    try:
        meta = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    except HttpError as e:
        hint = ""
        try:
            raw = e.content.decode(errors="replace") if e.content else ""
        except Exception:
            raw = str(e)
        if e.resp.status == 400 and "not supported for this document" in raw:
            hint = (
                "\nThis usually means the file is not a native Google Sheet "
                "(for example an Excel upload in Drive).\n\n"
                "Fix: Open it in Google Sheets → File → Save as Google Sheets "
                "(or create a new Google Sheet and copy your table).\n"
                "Then update SPREADSHEET_ID in push_grades_to_sheets.py with the ID "
                "from the new document URL (/d/<ID>/edit).\n"
            )
        print(f"Sheets API error ({e.resp.status}): {e.reason}{hint}", file=sys.stderr)
        sys.exit(1)
    for s in meta.get("sheets", []):
        props = s.get("properties", {})
        if props.get("sheetId") == sheet_gid:
            return props["title"]
    print(f"No sheet with gid={sheet_gid} in this spreadsheet.", file=sys.stderr)
    sys.exit(1)


def a1_range(sheet_title: str, a1: str) -> str:
    safe = sheet_title.replace("'", "''")
    return f"'{safe}'!{a1}"


def col_letter_0based(idx: int) -> str:
    s = ""
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def read_reg_column_map(
    service, spreadsheet_id: str, sheet_title: str
) -> dict[str, list[int]]:
    """Map normalized registration -> list of 1-based sheet rows (Column D)."""
    end_row = DATA_START_ROW_1BASED + MAX_SCAN_ROWS - 1
    rng = a1_range(
        sheet_title,
        f"D{DATA_START_ROW_1BASED}:D{end_row}",
    )
    res = (
        service.spreadsheets()
        .values()
        .get(spreadsheetId=spreadsheet_id, range=rng, majorDimension="ROWS")
        .execute()
    )
    rows = res.get("values", [])
    reg_to_rows: dict[str, list[int]] = defaultdict(list)
    for i, row in enumerate(rows):
        row_1based = DATA_START_ROW_1BASED + i
        cell = row[0] if row else ""
        nr = norm_reg(cell)
        if nr:
            reg_to_rows[nr].append(row_1based)
    return reg_to_rows


def resolve_registration_column(df: pd.DataFrame) -> str:
    for h in REG_HEADER_NAMES:
        if h in df.columns:
            return h
    for c in df.columns:
        cl = str(c).strip().lower()
        if "reg" in cl and "name" not in cl:
            return c
    print(
        "Could not find registration column. Expected one of:",
        REG_HEADER_NAMES,
        file=sys.stderr,
    )
    sys.exit(1)


def read_grades_dataframe(path: str, sheet_name: str) -> pd.DataFrame:
    if not os.path.isfile(path):
        print(f"Grades file not found: {path}", file=sys.stderr)
        sys.exit(1)
    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def grade_value_for_sheet(v) -> int | float | None:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        if float(v) == 1.0:
            return 1
        if float(v) == 0.5:
            return 0.5
        if float(v) == 0.0:
            return 0
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    try:
        x = float(s)
        if x == 1.0:
            return 1
        if x == 0.5:
            return 0.5
        if x == 0.0:
            return 0
        return x
    except ValueError:
        return None


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Push grades from Excel to Google Sheet by registration number."
    )
    parser.add_argument(
        "-i",
        "--input",
        default=DEFAULT_GRADES_XLSX,
        help="Local Excel grades file",
    )
    parser.add_argument(
        "--sheet",
        default=DEFAULT_GRADES_SHEET,
        help="Worksheet name inside the Excel file",
    )
    parser.add_argument(
        "--spreadsheet-id",
        default=SPREADSHEET_ID,
        help="Google Spreadsheet ID (from the /d/.../ URL)",
    )
    parser.add_argument(
        "--gid",
        type=int,
        default=SHEET_GID,
        help="Target tab sheetId (gid= in URL)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Print planned updates without calling the API",
    )
    args = parser.parse_args()

    df = read_grades_dataframe(args.input, args.sheet)
    reg_col = resolve_registration_column(df)

    student_cols = {"Student name", "Name", "Student", "student name"}
    assignment_cols = [
        c
        for c in df.columns
        if c != reg_col and str(c).strip() and c not in student_cols
    ]
    if not assignment_cols:
        print("No assignment columns found after registration column.", file=sys.stderr)
        sys.exit(1)

    use_cols = assignment_cols[:NUM_GRADE_COLUMNS]
    if len(assignment_cols) > NUM_GRADE_COLUMNS:
        print(
            f"Note: only first {NUM_GRADE_COLUMNS} assignment columns are written to F–J:",
            use_cols,
        )

    service = get_sheets_service()
    sheet_title = sheet_title_for_gid(service, args.spreadsheet_id, args.gid)
    reg_map = read_reg_column_map(service, args.spreadsheet_id, sheet_title)
    dup_in_sheet = {r: rows for r, rows in reg_map.items() if len(rows) > 1}

    value_data = []
    format_requests = []
    not_in_sheet = []
    dup_sheet_used_first = []
    skipped_no_reg = []
    updated = []

    for _, row in df.iterrows():
        nr = norm_reg(row.get(reg_col))
        if not nr:
            skipped_no_reg.append(row.get(reg_col))
            continue

        rows_for_reg = reg_map.get(nr)
        if not rows_for_reg:
            not_in_sheet.append(nr)
            continue

        if len(rows_for_reg) > 1:
            dup_sheet_used_first.append((nr, rows_for_reg))

        target_row = rows_for_reg[0]

        grades = []
        for c in use_cols:
            grades.append(grade_value_for_sheet(row.get(c)))

        if args.dry_run:
            updated.append((nr, target_row, grades))
            continue

        col_start = col_letter_0based(GRADE_START_COL_0BASED)
        col_end = col_letter_0based(GRADE_START_COL_0BASED + NUM_GRADE_COLUMNS - 1)
        rng = a1_range(sheet_title, f"{col_start}{target_row}:{col_end}{target_row}")
        display = ["" if g is None else g for g in grades]
        while len(display) < NUM_GRADE_COLUMNS:
            display.append("")
        value_data.append({"range": rng, "values": [display[:NUM_GRADE_COLUMNS]]})

        format_requests.append(
            {
                "repeatCell": {
                    "range": {
                        "sheetId": args.gid,
                        "startRowIndex": target_row - 1,
                        "endRowIndex": target_row,
                        "startColumnIndex": GRADE_START_COL_0BASED,
                        "endColumnIndex": GRADE_START_COL_0BASED + NUM_GRADE_COLUMNS,
                    },
                    "cell": {
                        "userEnteredFormat": {"backgroundColor": TEAL_BACKGROUND}
                    },
                    "fields": "userEnteredFormat.backgroundColor",
                }
            }
        )
        updated.append((nr, target_row, grades))

    if args.dry_run:
        print("Dry run (no writes): tab", repr(sheet_title), "gid=", args.gid)
        print("Would update", len(updated), "rows (first matching row if duplicate Reg # in Column D).")
        for item in updated[:25]:
            print(" ", item)
        if len(updated) > 25:
            print(" ...")
        if dup_in_sheet:
            print(
                "Warning: duplicate Reg # in sheet Column D (using first row only):",
                list(dup_in_sheet.keys())[:25],
            )
        if not_in_sheet:
            print("Reg # from Excel not found in Column D:", len(not_in_sheet), not_in_sheet[:40])
        sys.exit(0)

    if dup_sheet_used_first:
        print(
            "Warning: duplicate Reg # in Column D — wrote to the first row only. Fix the sheet to be 100% unambiguous:",
            dup_sheet_used_first[:15],
        )

    if value_data:
        for i in range(0, len(value_data), 100):
            chunk = value_data[i : i + 100]
            service.spreadsheets().values().batchUpdate(
                spreadsheetId=args.spreadsheet_id,
                body={"valueInputOption": "USER_ENTERED", "data": chunk},
            ).execute()

    if format_requests:
        for i in range(0, len(format_requests), 100):
            service.spreadsheets().batchUpdate(
                spreadsheetId=args.spreadsheet_id,
                body={"requests": format_requests[i : i + 100]},
            ).execute()

    print("Tab:", sheet_title, "(gid=", args.gid, ")")
    print("Rows updated:", len(updated))
    print("Assignment columns -> F..J:", use_cols)
    if not_in_sheet:
        print("Reg # not found in sheet Column D:", len(not_in_sheet), not_in_sheet[:30])
    if skipped_no_reg:
        sn = [x for x in skipped_no_reg if x is not None and str(x).strip()]
        if sn:
            print("Skipped rows (empty registration):", len(sn))


if __name__ == "__main__":
    main()
