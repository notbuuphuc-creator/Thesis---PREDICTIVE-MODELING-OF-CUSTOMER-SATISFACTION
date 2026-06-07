import pandas as pd
import os
import sys

# Set output to utf-8
sys.stdout.reconfigure(encoding='utf-8')

def get_cols(path, sheet=None):
    try:
        if sheet:
            df = pd.read_excel(path, sheet_name=sheet, nrows=0)
        else:
            df = pd.read_excel(path, nrows=0)
        return df.columns.tolist()
    except Exception as e:
        return [f"Error: {e}"]

nexus_plus = r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🏴 Chi tiết Audit Plus_Chi tiết.xlsx"
nexus_khbm = r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🚩Chi tiết KHBM_Chi tiết.xlsx"
report_10 = r"c:\Claude code\MS\Report CellphoneS 202510.xlsx"

with open(r"c:\Claude code\MS\columns_inventory.txt", "w", encoding="utf-8") as f:
    f.write("--- Nexus Plus ---\n")
    f.write("\n".join(get_cols(nexus_plus)) + "\n\n")
    f.write("--- Nexus KHBM ---\n")
    f.write("\n".join(get_cols(nexus_khbm)) + "\n\n")
    f.write("--- Report 10 Trade Audit Plus ---\n")
    f.write("\n".join(get_cols(report_10, "Trade Audit Plus")) + "\n\n")
    f.write("--- Report 10 Mystery ---\n")
    f.write("\n".join(get_cols(report_10, "Mystery")) + "\n\n")
    f.write("--- Report 10 Trade Audit ---\n")
    f.write("\n".join(get_cols(report_10, "Trade Audit")) + "\n\n")
