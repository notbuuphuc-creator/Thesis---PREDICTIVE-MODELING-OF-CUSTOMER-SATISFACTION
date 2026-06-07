import pandas as pd
import os

files = [
    "Audit Store_112025 (1).xlsx",
    "Audit Store_122025 (3).xlsx",
    "Audit Store_012026 (3).xlsx",
    "Audit Store_022026 (2).xlsx",
    "Audit Store_032026 (3).xlsx",
    "Copy of Audit Store_102025.xlsx"
]

for file in files:
    if os.path.exists(file):
        print(f"--- {file} ---")
        try:
            # Load only first few rows to see structure
            df = pd.read_excel(file, nrows=5)
            print("Columns:", df.columns.tolist())
            # Usually these files have worksheets like 'Criteria' or 'Raw Data'?
            # Let's check sheet names
            xl = pd.ExcelFile(file)
            print("Sheets:", xl.sheet_names)
            for sheet in xl.sheet_names:
                df_sheet = pd.read_excel(file, sheet_name=sheet, nrows=5)
                print(f"Sheet '{sheet}' Columns:", df_sheet.columns.tolist())
        except Exception as e:
            print(f"Error reading {file}: {e}")
        print("\n")
