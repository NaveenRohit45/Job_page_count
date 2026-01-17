import os
from openpyxl import load_workbook, Workbook
from tkinter import Tk, filedialog

# -------------------------------------------------
# File Picker
# -------------------------------------------------
Tk().withdraw()
file_path = filedialog.askopenfilename(
    title="Select Excel file",
    filetypes=[("Excel files", "*.xlsx")]
)

if not file_path:
    raise SystemExit("❌ No file selected")

# -------------------------------------------------
# Load Workbook
# -------------------------------------------------
wb = load_workbook(file_path, data_only=True)

# 🔑 CANONICAL HEADER KEYS (lowercase only)
TARGET_HEADERS = {
    "pages": ["pages", "page"],
    "clean_up": ["clean up", "cleanup", "clean-up"],
    "conversion": ["conversion", "convert"],

    # ✅ Added 3 new roles
    "qc_reading": [
        "qc reading", "qcreading", "qc read", "qc"
    ],
    "compare_1": [
        "1st compare", "first compare", "1stcompare", "compare 1", "compare-1"
    ],
    "compare_2": [
        "2nd compare", "second compare", "2ndcompare", "compare 2", "compare-2"
    ],
}

def find_headers(ws, max_rows=10):
    """
    Detect header row and column indexes
    """
    for r in range(1, max_rows + 1):
        headers = {}
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=r, column=c).value
            if isinstance(val, str):
                text = val.strip().lower()
                for key, variants in TARGET_HEADERS.items():
                    if text in variants:
                        headers[key] = c

        # ✅ Must have Pages + at least one role
        if "pages" in headers and any(
            k in headers for k in ("clean_up", "conversion", "qc_reading", "compare_1", "compare_2")
        ):
            return r, headers

    return None, {}

# -------------------------------------------------
# Collect Sheet-wise Data
# -------------------------------------------------
records = []

ROLE_LABELS = {
    "clean_up": "Clean up",
    "conversion": "Conversion",
    "qc_reading": "QC Reading",
    "compare_1": "1st Compare",
    "compare_2": "2nd Compare",
}

for ws in wb.worksheets:
    header_row, headers = find_headers(ws)

    if not header_row:
        continue

    pages_col = headers["pages"]

    for r in range(header_row + 1, ws.max_row + 1):
        pages = ws.cell(row=r, column=pages_col).value
        if not isinstance(pages, (int, float)):
            continue

        pages = int(pages)

        for key, label in ROLE_LABELS.items():
            col = headers.get(key)
            if not col:
                continue

            name = ws.cell(row=r, column=col).value
            if isinstance(name, str) and name.strip():
                records.append([
                    ws.title,
                    label,
                    name.strip(),
                    pages
                ])

# -------------------------------------------------
# Write Output Workbook
# -------------------------------------------------
out_wb = Workbook()
ws_out = out_wb.active
ws_out.title = "Sheetwise Details"

ws_out.append(["Sheet Name", "Role", "Person", "Pages"])

for row in records:
    ws_out.append(row)

# -------------------------------------------------
# Save in Same Folder
# -------------------------------------------------
folder = os.path.dirname(file_path)
base = os.path.splitext(os.path.basename(file_path))[0]

output_path = os.path.join(folder, f"{base}_page_count.xlsx")
out_wb.save(output_path)

print("✅ Sheet-wise report created (Clean up + Conversion + QC Reading + 1st Compare + 2nd Compare)")
print(f"📁 Saved at: {output_path}")
