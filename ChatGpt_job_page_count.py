import os
import re
import pandas as pd
from openpyxl import load_workbook
from tkinter import Tk, filedialog

# =================================================
# FILE PICKER
# =================================================
Tk().withdraw()
file_path = filedialog.askopenfilename(
    title="Select Excel file",
    filetypes=[("Excel files", "*.xlsx")]
)
if not file_path:
    raise SystemExit("❌ No file selected")

folder = os.path.dirname(file_path)
base = os.path.splitext(os.path.basename(file_path))[0]
output_excel = os.path.normpath(os.path.join(folder, f"{base}_Report.xlsx"))

wb = load_workbook(file_path, data_only=True)

# =================================================
# SETTINGS
# =================================================
PRODUCTION_MIN_LASTCOL = 13  # Column M = 13

TARGET_HEADERS = {
    "pages": ["pages", "page"],
    "clean_up": ["clean up", "cleanup", "clean-up"],
    "conversion": ["conversion", "convert"],
    "qc_reading": ["qc reading", "qc read", "qcreading", "qc"],
    "compare_1": ["1st compare", "first compare", "1stcompare", "compare 1", "compare-1"],
    "compare_2": ["2nd compare", "second compare", "2ndcompare", "compare 2", "compare-2"],
}

ROLE_LABELS = {
    "clean_up": "Clean up",
    "conversion": "Conversion",
    "qc_reading": "QC Reading",
    "compare_1": "1st Compare",
    "compare_2": "2nd Compare",
}

IGNORE_PARTS = {
    "no edits", "no edit", "edit", "edits",
    "no issues", "no issue", "issues", "issue",
    "issues found", "issue found",
    "done", "ok", "nil", "na", "n/a", "-", "--"
}

# =================================================
# HELPER FUNCTIONS
# =================================================
def is_status_token(token: str) -> bool:
    """Return True if token is NOT a person (status words)."""
    t = token.strip().lower()
    if not t:
        return True
    if t in IGNORE_PARTS:
        return True

    # contains match (handles: "no edits done", "edits completed")
    for kw in ["edit", "issue", "done", "ok", "no edit", "no issue"]:
        if kw in t:
            return True

    return False


def split_names(name_str: str):
    """Split by '/', remove status words like '/no edits'."""
    parts = re.split(r"\s*/\s*", str(name_str).strip())
    clean_parts = []
    for p in parts:
        token = p.strip()
        if not token:
            continue
        if is_status_token(token):
            continue
        clean_parts.append(token)
    return clean_parts


def parse_done_pages_from_comment(comment_text: str):
    """
    Parse comment patterns:
      '1-50 page done' -> 50
      '1 to 50 pages done' -> 50
      '50 pages done' -> 50
    """
    if not comment_text:
        return None
    text = comment_text.lower().strip()

    m = re.search(r"(\d+)\s*(?:-|to)\s*(\d+)", text)
    if m:
        a = int(m.group(1))
        b = int(m.group(2))
        return max(a, b)

    m2 = re.search(r"(\d+)\s*page", text)
    if m2:
        return int(m2.group(1))

    return None


def distribute_pages(names, total_pages, done_pages=None):
    """
    Allocation:
      - If comment parsed and exactly 2 names: first gets done_pages, second gets remainder
      - Otherwise: equal split
    """
    n = len(names)

    if done_pages is not None and n == 2:
        first = min(done_pages, total_pages)
        second = total_pages - first
        return [(names[0], first), (names[1], second)]

    base = total_pages // n
    rem = total_pages % n
    out = []
    for i, nm in enumerate(names):
        out.append((nm, base + (1 if i < rem else 0)))
    return out


def detect_table_last_col(ws, header_row, scan_rows=60):
    """
    Detect how WIDE table is: max non-empty col in header row + next rows.
    """
    max_col = 0
    end_row = min(ws.max_row, header_row + scan_rows)

    for r in range(header_row, end_row + 1):
        row_max = 0
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=r, column=c).value
            if val not in (None, ""):
                row_max = c
        max_col = max(max_col, row_max)

    return max_col


def match_header_row(ws, row_num):
    """
    Check if this row contains table headers.
    Return a dict key->col if detected else {}.
    """
    found = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=row_num, column=c).value
        if isinstance(val, str):
            txt = val.strip().lower()
            for key, variants in TARGET_HEADERS.items():
                if txt in variants:
                    found[key] = c

    # must have Pages + at least one role column
    if "pages" in found and any(k in found for k in ROLE_LABELS.keys()):
        return found
    return {}


def find_first_main_table_header(ws, max_rows=30):
    """
    Find first Production (main) header row.
    """
    for r in range(1, min(ws.max_row, max_rows) + 1):
        found = match_header_row(ws, r)
        if found:
            return r, found
    return None, {}


def find_total_pages_row(ws, start_row):
    """
    Find row where 'Total Pages' appears in first 1-3 columns.
    Used to stop main production table.
    """
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, 4):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and "total pages" in v.lower():
                return r
    return None


def extract_table(ws, header_row, headers_map, table_type, max_empty_break=20):
    """
    Extract rows from a table starting after header_row.
    Stops when too many empty rows appear OR reaches end.
    Returns list of records: [Sheet Name, TableType, Role, Person, Pages, HeaderRow]
    """
    records = []
    pages_col = headers_map["pages"]

    empty_run = 0

    for r in range(header_row + 1, ws.max_row + 1):
        pages = ws.cell(row=r, column=pages_col).value

        # detect table end by empty pages
        if pages in (None, ""):
            empty_run += 1
            if empty_run >= max_empty_break:
                break
            continue
        else:
            empty_run = 0

        if not isinstance(pages, (int, float)):
            continue
        pages = int(pages)

        for role_key, role_label in ROLE_LABELS.items():
            col = headers_map.get(role_key)
            if not col:
                continue

            cell_obj = ws.cell(row=r, column=col)
            name_val = cell_obj.value

            if not isinstance(name_val, str) or not name_val.strip():
                continue
            name_val = name_val.strip()

            comment_text = cell_obj.comment.text if cell_obj.comment else None

            def add_record(person, assigned_pages):
                records.append([ws.title, table_type, role_label, person, assigned_pages, header_row])

            if "/" in name_val:
                people = split_names(name_val)

                # Santhosh/no edits => ['Santhosh']
                if len(people) == 1:
                    add_record(people[0], pages)
                    continue
                if len(people) == 0:
                    continue

                done_pages = parse_done_pages_from_comment(comment_text)
                assignments = distribute_pages(people, pages, done_pages)

                for person, assigned_pages in assignments:
                    if assigned_pages > 0:
                        add_record(person, assigned_pages)
            else:
                if not is_status_token(name_val):
                    add_record(name_val, pages)

    return records


# =================================================
# MAIN EXTRACTION
# =================================================
production_records = []
job_edits_records = []

for ws in wb.worksheets:
    # 1) Find MAIN header in the top part of sheet
    main_header_row, main_headers = find_first_main_table_header(ws)

    if not main_header_row:
        continue

    # MAIN table ends near "Total Pages"
    total_row = find_total_pages_row(ws, main_header_row + 1)

    # 2) Extract MAIN production table ONLY UNTIL Total Pages row
    #    We'll temporarily limit ws.max_row scanning by using "empty row run" logic.
    #    But we also ensure we stop at Total Pages row.
    #    So we extract manually until stop_row.

    # Determine last col for classification (main almost always production)
    main_last_col = detect_table_last_col(ws, main_header_row)
    main_type = "PRODUCTION" if main_last_col >= PRODUCTION_MIN_LASTCOL else "JOB_EDITS"

    # Extract main table rows with stop condition at Total Pages
    pages_col = main_headers["pages"]
    empty_run = 0

    for r in range(main_header_row + 1, ws.max_row + 1):
        # stop at Total Pages row if found
        if total_row and r >= total_row:
            break

        pages = ws.cell(row=r, column=pages_col).value

        if pages in (None, ""):
            empty_run += 1
            if empty_run >= 20:
                break
            continue
        else:
            empty_run = 0

        if not isinstance(pages, (int, float)):
            continue
        pages = int(pages)

        for role_key, role_label in ROLE_LABELS.items():
            col = main_headers.get(role_key)
            if not col:
                continue

            cell_obj = ws.cell(row=r, column=col)
            name_val = cell_obj.value

            if not isinstance(name_val, str) or not name_val.strip():
                continue
            name_val = name_val.strip()

            comment_text = cell_obj.comment.text if cell_obj.comment else None

            def add_main_record(person, assigned_pages):
                rec = [ws.title, "PRODUCTION", role_label, person, assigned_pages, main_header_row]
                production_records.append(rec)

            if "/" in name_val:
                people = split_names(name_val)

                # Santhosh/no edits => ['Santhosh']
                if len(people) == 1:
                    add_main_record(people[0], pages)
                    continue
                if len(people) == 0:
                    continue

                done_pages = parse_done_pages_from_comment(comment_text)
                assignments = distribute_pages(people, pages, done_pages)

                for person, assigned_pages in assignments:
                    if assigned_pages > 0:
                        add_main_record(person, assigned_pages)
            else:
                if not is_status_token(name_val):
                    add_main_record(name_val, pages)

    # 3) BELOW MAIN table → scan for additional tables and classify each one by width
    scan_start = (total_row + 1) if total_row else (main_header_row + 30)

    # scan rows below to find additional header rows
    r = scan_start
    while r <= ws.max_row:
        found_headers = match_header_row(ws, r)

        if found_headers:
            # determine this table width
            last_col = detect_table_last_col(ws, r)
            table_type = "PRODUCTION" if last_col >= PRODUCTION_MIN_LASTCOL else "JOB_EDITS"

            # Extract this table
            extracted = extract_table(ws, r, found_headers, table_type)

            if table_type == "PRODUCTION":
                production_records.extend(extracted)
            else:
                job_edits_records.extend(extracted)

            # jump ahead to reduce scanning
            r = r + 10
        else:
            r += 1


# =================================================
# DATAFRAMES
# =================================================
prod_df = pd.DataFrame(
    production_records,
    columns=["Sheet Name", "TableType", "Role", "Person", "Pages", "HeaderRow"]
)

job_df = pd.DataFrame(
    job_edits_records,
    columns=["Sheet Name", "TableType", "Role", "Person", "Pages", "HeaderRow"]
)

all_df = pd.concat([prod_df, job_df], ignore_index=True)

if all_df.empty:
    raise SystemExit("❌ No matching data extracted. Check headers + Pages column.")

# ✅ Fix FutureWarning permanently
all_df["Pages"] = pd.to_numeric(all_df["Pages"], errors="coerce").fillna(0).astype(int)

# =================================================
# SUMMARIES
# =================================================
summary_by_person_role = (
    all_df.groupby(["Person", "Role"])["Pages"]
    .sum()
    .reset_index()
    .sort_values(["Role", "Pages"], ascending=[True, False])
)

summary_by_role = (
    all_df.groupby("Role")["Pages"]
    .sum()
    .reset_index()
    .sort_values("Pages", ascending=False)
)

summary_by_sheet_role = (
    all_df.groupby(["Sheet Name", "Role"])["Pages"]
    .sum()
    .reset_index()
    .sort_values(["Sheet Name", "Role"])
)

grand_total_dashboard = (
    all_df.pivot_table(
        index="Person",
        columns="Role",
        values="Pages",
        aggfunc="sum",
        fill_value=0
    )
    .reset_index()
)

# =================================================
# SAVE OUTPUT EXCEL REPORT
# =================================================
with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
    prod_df.to_excel(writer, index=False, sheet_name="Production_Details")
    job_df.to_excel(writer, index=False, sheet_name="Job_Edits_Details")
    summary_by_person_role.to_excel(writer, index=False, sheet_name="Summary_By_Person_Role")
    summary_by_role.to_excel(writer, index=False, sheet_name="Summary_By_Role")
    summary_by_sheet_role.to_excel(writer, index=False, sheet_name="Summary_By_Sheet_Role")
    grand_total_dashboard.to_excel(writer, index=False, sheet_name="Grand_Total_Dashboard")

print("✅ Report Created Successfully")
print(f"📁 Saved at: {output_excel}")
print(f"✅ Production rows: {len(prod_df)} | Job_Edits rows: {len(job_df)}")
