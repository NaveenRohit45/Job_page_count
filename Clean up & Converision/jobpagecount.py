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
    # "qc_edits": ["qc correction", "qc correction(s)", "qccorrection"],
    # "compare": ["1st compare", "first compare", "1stcompare"],
}

def find_headers(ws, max_rows=10):
    for r in range(1, max_rows + 1):
        headers = {}
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=r, column=c).value
            if isinstance(val, str):
                text = val.strip().lower()
                for key, variants in TARGET_HEADERS.items():
                    if text in variants:
                        headers[key] = c

        if "pages" in headers and any(
            k in headers for k in ("clean_up", "conversion")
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

output_path = os.path.join(
    folder,
    f"{base}_page_count.xlsx"
)

out_wb.save(output_path)

print("✅ Sheet-wise cleanup, conversion, QC & compare report created")
print(f"📁 Saved at: {output_path}")
