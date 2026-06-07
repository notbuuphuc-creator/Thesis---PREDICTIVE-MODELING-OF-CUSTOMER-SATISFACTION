import pandas as pd
import os

ROOT = r"c:\Claude code\MS"
months = ["202510", "202511", "202512", "202601", "202602", "202603"]

def find_header(xl, sheet):
    df_raw = pd.read_excel(xl, sheet_name=sheet, nrows=20, header=None)
    for i, row in df_raw.iterrows():
        s = " ".join([str(v) for v in row.values]).lower()
        if "kpi" in s or "mã cửa hàng" in s or "câu hỏi" in s:
            return i
    return 0

with open("report_inspection.txt", "w", encoding="utf-8") as f:
    for m in months:
        f.write(f"\n--- Month: {m} ---\n")
        path = os.path.join(ROOT, f"Report CellphoneS {m}.xlsx")
        if m == "202601" and not os.path.exists(path):
            path = os.path.join(ROOT, "Report CellphoneS 202601_update 0207.xlsx")
        
        if not os.path.exists(path):
            f.write(f"File {path} not found\n")
            continue
            
        xl = pd.ExcelFile(path)
        for sheet in ['Mystery', 'Trade Audit Plus', 'Trade Audit']:
            if sheet in xl.sheet_names:
                f.write(f"\nSheet: {sheet}\n")
                h = find_header(xl, sheet)
                df = pd.read_excel(xl, sheet_name=sheet, header=h, nrows=5)
                f.write(f"Columns: {list(df.columns)}\n")
                f.write(f"Samples:\n{df.iloc[:,:10].to_string()}\n")
