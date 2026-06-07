import pandas as pd
import os
import sys

if sys.stdout.encoding != 'utf-8':
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

file = "Audit Store_032026 (3).xlsx"
xl = pd.ExcelFile(file)

with open("scratch/audit_columns_detail.txt", "w", encoding="utf-8") as f:
    for sheet in ['CPS TRADE AUDIT_0326', 'CPS 0326_TRADE AUDIT+', 'Mystery_CpS T3']:
        f.write(f"--- Sheet: {sheet} ---\n")
        df = pd.read_excel(xl, sheet_name=sheet, nrows=20)
        f.write(f"Columns: {df.columns.tolist()}\n")
        f.write(f"First 10 rows:\n{df.head(10).to_string()}\n\n")

print("Detailed columns saved to scratch/audit_columns_detail.txt")
