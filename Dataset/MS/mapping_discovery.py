import pandas as pd
import os
import sys

def scan():
    with open(r"c:\Claude code\MS\mapping_discovery.txt", "w", encoding="utf-8") as out:
        # Load Mapping CSV
        mapping_df = pd.read_csv(r"c:\Claude code\MS\RSQS_Dimension_Mapping.csv")
        out.write("--- RSQS Dimension Mapping Sample ---\n")
        out.write(mapping_df.head(10).to_string() + "\n\n")

        # Load Nexus Columns
        nexus_plus = pd.read_excel(r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🏴 Chi tiết Audit Plus_Chi tiết.xlsx", nrows=0)
        nexus_khbm = pd.read_excel(r"c:\Claude code\MS\KẾT QUẢ CHẤM ĐIỂM NEXUS_🚩Chi tiết KHBM_Chi tiết.xlsx", nrows=0)
        
        out.write("--- Nexus Plus Columns ---\n")
        out.write("\n".join(nexus_plus.columns.tolist()) + "\n\n")
        out.write("--- Nexus KHBM Columns ---\n")
        out.write("\n".join(nexus_khbm.columns.tolist()) + "\n\n")

        # Check Audit Store File (Oct 2025)
        path_audit_store = r"c:\Claude code\MS\Copy of Audit Store_102025.xlsx"
        xl = pd.ExcelFile(path_audit_store)
        out.write(f"--- Audit Store Sheets: {xl.sheet_names} ---\n\n")
        for sheet in xl.sheet_names:
            df = pd.read_excel(path_audit_store, sheet_name=sheet, nrows=5)
            out.write(f"Sheet: {sheet}\n")
            out.write(df.to_string() + "\n\n")

        # Check Report CellphoneS (Oct 2025)
        path_report = r"c:\Claude code\MS\Report CellphoneS 202510.xlsx"
        xl_report = pd.ExcelFile(path_report)
        out.write(f"--- Report CellphoneS Sheets: {xl_report.sheet_names} ---\n\n")
        for sheet in ["Trade Audit Plus", "Mystery", "Trade Audit"]:
            df = pd.read_excel(path_report, sheet_name=sheet, nrows=5)
            out.write(f"Sheet: {sheet}\n")
            out.write(df.to_string() + "\n\n")

scan()
