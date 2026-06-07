import pandas as pd
import os

def inspect_file(path, sheet=None):
    print(f"\n--- {os.path.basename(path)} ({sheet}) ---")
    try:
        if sheet:
            df = pd.read_excel(path, sheet_name=sheet, nrows=2)
        else:
            df = pd.read_excel(path, nrows=2)
        print("Columns:", df.columns.tolist())
        # print("First Row Sample:", df.iloc[0].to_dict())
    except Exception as e:
        print(f"Error: {e}")

# Nexus Files
# Using wildcards or exact names in code
nexus_plus = r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🏴 Chi tiết Audit Plus_Chi tiết.xlsx"
nexus_khbm = r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🚩Chi tiết KHBM_Chi tiết.xlsx"

inspect_file(nexus_plus)
inspect_file(nexus_khbm)

# Report Files
report_10 = r"c:\Claude code\MS\Report CellphoneS 202510.xlsx"
inspect_file(report_10, "Trade Audit Plus")
inspect_file(report_10, "Mystery")
