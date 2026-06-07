import pandas as pd
import os

files = [
    "KẾT QUẢ CHẤM ĐIỂM NEXUS_🏴 Chi tiết Audit Plus_Chi tiết.xlsx",
    "KẾT QUẢ CHẤM ĐIỂM NEXUS_🚩Chi tiết KHBM_Chi tiết.xlsx"
]

for f in files:
    path = os.path.join(r"c:\Claude code\MS", f)
    print(f"--- Inspecting {f} ---")
    try:
        df = pd.read_excel(path)
        print("Columns:")
        print(df.columns.tolist())
        print("\nHead:")
        print(df.head(2).to_string())
        print("\n" + "="*50 + "\n")
    except Exception as e:
        print(f"Error reading {f}: {e}")
