import os
import re
from collections import defaultdict
from openpyxl import load_workbook, Workbook
from tkinter import Tk, filedialog

# -------------------------------------------------
# 1. Configuration
# -------------------------------------------------
# 📏 COLUMN THRESHOLD RULE:
# > 12 columns (Column L) = Real Production
# < 12 columns = Job Edits (Small tables)
COLUMN_THRESHOLD = 13

TARGET_HEADERS = {
    "clean_up": ["clean up", "cleanup", "clean-up", "clean"],
    "conversion": ["conversion", "convert"],
    "qc_reading": ["qc reading", "qcreading", "qc read", "qc"],
    "compare_1": ["1st compare", "first compare", "1stcompare", "compare 1", "compare-1"],
    "compare_2": ["2nd compare", "second compare", "2ndcompare", "compare 2", "compare-2"],
    "pages": ["pages", "page"]
}

ROLE_LABELS = {
    "clean_up": "Clean Up",
    "conversion": "Conversion",
    "qc_reading": "QC Reading",
    "compare_1": "1st Compare",
    "compare_2": "2nd Compare",
}

IGNORE_TERMS = ["edit", "edits", "no edit", "no edits", "none", "ok", "done", "na", "n/a"]

# Storage for Real Production (Separated by Role)
main_production_data = {label: defaultdict(float) for label in ROLE_LABELS.values()}

# Storage for Job Edits (Separated by Role)
# We use the same structure so we can sum them up!
job_edits_summary = {label: defaultdict(float) for label in ROLE_LABELS.values()}


# -------------------------------------------------
# 2. Helpers
# -------------------------------------------------
def get_pages_from_comment(comment_text):
    if not comment_text: return None
    match = re.search(r'(\d+)\s*-\s*(\d+)', comment_text)
    if match:
        return abs(int(match.group(2)) - int(match.group(1))) + 1
    return None


def get_headers_from_row(ws, r):
    headers = {}
    max_col_found = 0
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=r, column=c).value
        if isinstance(val, str):
            text = val.strip().lower()
            for key, variants in TARGET_HEADERS.items():
                if text in variants:
                    headers[key] = c
                    if c > max_col_found: max_col_found = c
    if "pages" in headers:
        return headers, max_col_found
    return None, 0


def assign_data(ws, r, col_idx, total_pages, role_label, storage_dict):
    """Calculates split and adds to the provided dictionary (storage_dict)."""
    cell = ws.cell(row=r, column=col_idx)
    person_name = cell.value

    if not isinstance(person_name, str) or not person_name.strip(): return

    raw_text = person_name.strip()
    parts = raw_text.split("/")

    # Filter
    valid_names = [p.strip() for p in parts if p.strip().lower() not in IGNORE_TERMS and p.strip()]
    if not valid_names: return

    # Logic
    assigned = {}
    if len(valid_names) > 1:
        comment_text = cell.comment.text if cell.comment else ""
        custom_count = get_pages_from_comment(comment_text)

        if custom_count is not None:
            p1 = min(custom_count, total_pages)
            assigned[valid_names[0]] = p1
            others = valid_names[1:]
            if others:
                share = (total_pages - p1) / len(others)
                for o in others: assigned[o] = share
        else:
            share = total_pages / len(valid_names)
            for p in valid_names: assigned[p] = share
    else:
        assigned[valid_names[0]] = total_pages

    # Add to Sum
    for name, pages in assigned.items():
        storage_dict[role_label][name] += pages


# -------------------------------------------------
# 3. Main Logic
# -------------------------------------------------
root = Tk()
root.withdraw()
file_path = filedialog.askopenfilename(title="Select Excel file", filetypes=[("Excel files", "*.xlsx")])
if not file_path: exit()

wb = load_workbook(file_path, data_only=True)
print("⏳ Processing...")

for ws in wb.worksheets:
    found_tables = []
    for r in range(1, ws.max_row + 1):
        h, max_col = get_headers_from_row(ws, r)
        if h: found_tables.append((r, h, max_col))

    if not found_tables: continue

    for i, (start_r, headers, width) in enumerate(found_tables):
        is_real_production = (width >= COLUMN_THRESHOLD)

        if i + 1 < len(found_tables):
            end_r = found_tables[i + 1][0] - 1
        else:
            end_r = ws.max_row

        p_col = headers["pages"]

        for r in range(start_r + 1, end_r + 1):
            pages_val = ws.cell(row=r, column=p_col).value
            if not isinstance(pages_val, (int, float)): continue

            for role_key, role_label in ROLE_LABELS.items():
                col_idx = headers.get(role_key)
                if col_idx:
                    if is_real_production:
                        # Add to Main Dictionary
                        assign_data(ws, r, col_idx, int(pages_val), role_label, main_production_data)
                    else:
                        # Add to Edits Dictionary (Summing up)
                        assign_data(ws, r, col_idx, int(pages_val), role_label, job_edits_summary)

# -------------------------------------------------
# 4. Write Output
# -------------------------------------------------
out_wb = Workbook()
out_wb.remove(out_wb.active)

# 1. Main Production Sheets (One tab per role)
sheets_count = 0
for role_label, people_counts in main_production_data.items():
    if not people_counts: continue
    sheets_count += 1
    ws = out_wb.create_sheet(title=role_label)
    ws.column_dimensions['A'].width = 25
    ws.append(["Team Member", "Total Pages"])

    for name, total in sorted(people_counts.items(), key=lambda x: x[1], reverse=True):
        val = int(total) if total.is_integer() else round(total, 2)
        ws.append([name, val])

# 2. Job_Edits Sheet (Summarized)
# Check if there is ANY data in edits
has_edits = any(len(d) > 0 for d in job_edits_summary.values())

if has_edits:
    ws_edits = out_wb.create_sheet(title="Job_Edits")
    ws_edits.column_dimensions['A'].width = 20  # Role
    ws_edits.column_dimensions['B'].width = 25  # Name
    ws_edits.column_dimensions['C'].width = 15  # Pages

    # Header
    ws_edits.append(["Role", "Team Member", "Total Pages"])

    # Iterate through each role in the edits summary
    for role_label, people_counts in job_edits_summary.items():
        if not people_counts: continue

        # Sort people in this role by pages
        sorted_people = sorted(people_counts.items(), key=lambda x: x[1], reverse=True)

        for name, total in sorted_people:
            val = int(total) if total.is_integer() else round(total, 2)
            ws_edits.append([role_label, name, val])

folder = os.path.dirname(file_path)
base = os.path.splitext(os.path.basename(file_path))[0]
output_path = os.path.join(folder, f"{base}_Final_Summed_Report.xlsx")
out_wb.save(output_path)

print(f"✅ Success!")
print(f"📊 Main Data: {sheets_count} separate sheets.")
print(f"📝 Job_Edits: 1 sheet with SUMMARIZED totals for all small tables.")
print(f"📁 Saved: {output_path}")