import sys
import json
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

# =========================
# INPUT SAFETY CHECK
# =========================
if len(sys.argv) < 4:
    print("Missing arguments")
    sys.exit(1)

input_file = sys.argv[1]
output_file = sys.argv[2]
rules_file = sys.argv[3]

# =========================
# CREATE OUTPUT DIR IF NOT EXISTS
# =========================
os.makedirs(os.path.dirname(output_file), exist_ok=True)

# =========================
# LOAD RULES
# =========================
with open(rules_file, "r", encoding="utf-8") as f:
    rules = json.load(f)

# =========================
# LOAD EXCEL
# =========================
wb = load_workbook(input_file)

# =========================
# PROCESS EACH SHEET
# =========================
for sheet in wb.worksheets:

    # =========================
    # 1. HIDE COLUMNS
    # =========================
    for col in rules.get("hide_columns", []):
        sheet.column_dimensions[col].hidden = True

    # =========================
    # 2. ROW HEIGHT
    # =========================
    row_height = rules.get("row_height")
    if row_height:
        for row in range(1, sheet.max_row + 1):
            sheet.row_dimensions[row].height = row_height

    # =========================
    # 3. FONT SIZE (ALL CELLS)
    # =========================
    font_size = rules.get("font_size", 12)

    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(size=font_size)

    # =========================
    # 4. ALIGN LEFT (RULES)
    # =========================
    for col_letter in rules.get("align_left", []):
        for row in range(1, sheet.max_row + 1):
            sheet[f"{col_letter}{row}"].alignment = Alignment(horizontal="left")

    # =========================
    # 5. FIXED WIDTH (RULES)
    # =========================
    fixed_cols = rules.get("fixed_width", {})
    for col_letter, width in fixed_cols.items():
        sheet.column_dimensions[col_letter].width = width

    # =========================
    # 6. HARD RULES (YOUR CUSTOM)
    # =========================
    HARD_RULES = {
        "C": 4.71,
        "F": 5,
        "G": 5,
        "H": 7.30,
        "AC": 9.57
    }

    for col, width in HARD_RULES.items():
        sheet.column_dimensions[col].width = width

    # ALIGN HARD COLUMNS
    for row in range(1, sheet.max_row + 1):
        sheet[f"H{row}"].alignment = Alignment(horizontal="left")
        sheet[f"AC{row}"].alignment = Alignment(horizontal="left")

    # =========================
    # 7. AUTO FIT (SAFE SKIP)
    # =========================
    if rules.get("auto_fit", True):

        skip_cols = set(fixed_cols.keys()) | set(HARD_RULES.keys())

        for col in sheet.columns:
            col_letter = col[0].column_letter

            if col_letter in skip_cols:
                continue

            max_len = 0
            for cell in col:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))

            sheet.column_dimensions[col_letter].width = max_len + 2

    # =========================
    # 8. HIDE EMPTY COLUMNS
    # =========================
    if rules.get("hide_empty"):
        for col in sheet.columns:
            if all(cell.value is None for cell in col):
                sheet.column_dimensions[col[0].column_letter].hidden = True

    # =========================
    # 9. PAGE SETUP
    # =========================
    ps = rules.get("page_setup", {})

    if ps.get("orientation") == "landscape":
        sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    elif ps.get("orientation") == "portrait":
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT

    if "scale" in ps:
        sheet.page_setup.scale = ps["scale"]

    if ps.get("paper") == "legal":
        sheet.page_setup.paperSize = sheet.PAPERSIZE_LEGAL

    # =========================
    # 10. MARGINS
    # =========================
    margin = ps.get("margin", {})

    sheet.page_margins.top = margin.get("top", 0.5)
    sheet.page_margins.left = margin.get("left", 0.2)
    sheet.page_margins.right = margin.get("right", 0)
    sheet.page_margins.bottom = margin.get("bottom", 0.25)

# =========================
# SAVE FILE
# =========================
wb.save(output_file)

print("DONE")