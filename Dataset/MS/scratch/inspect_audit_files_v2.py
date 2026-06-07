import pandas as pd
import os
import sys

# Ensure output is UTF-8
if sys.stdout.encoding != 'utf-8':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

files = [
    "Copy of Audit Store_102025.xlsx",
    "Audit Store_112025 (1).xlsx",
    "Audit Store_122025 (3).xlsx",
    "Audit Store_012026 (3).xlsx",
    "Audit Store_022026 (2).xlsx",
    "Audit Store_032026 (3).xlsx"
]

results_path = "scratch/audit_info.txt"

with open(results_path, "w", encoding="utf-8") as f:
    for file in files:
        if os.path.exists(file):
            f.write(f"--- {file} ---\n")
            try:
                xl = pd.ExcelFile(file)
                f.write(f"Sheets: {xl.sheet_names}\n")
                for sheet in xl.sheet_names:
                    # Some files might have many sheets, let's look for likely ones
                    if any(x in sheet.lower() for x in ["công cụ", "criteria", "danh mục", "chi tiết"]):
                        df_sheet = pd.read_excel(file, sheet_name=sheet, nrows=10)
                        f.write(f"Sheet '{sheet}' Columns: {df_sheet.columns.tolist()}\n")
                        f.write(f"First 2 rows:\n{df_sheet.head(2).to_string()}\n")
            except Exception as e:
                f.write(f"Error reading {file}: {e}\n")
            f.write("\n")

print(f"Results written to {results_path}")
