import pandas as pd
import os

file_oct = 'Report CellphoneS 202510.xlsx'
xl = pd.ExcelFile(file_oct)

with open('scratch/raw_cols_utf8.txt', 'w', encoding='utf-8') as f:
    f.write("--- TRADE AUDIT PLUS COLUMNS ---\n")
    df_p = pd.read_excel(xl, sheet_name='Trade Audit Plus', nrows=1)
    f.write("\n".join(df_p.columns.astype(str).tolist()))
    
    f.write("\n\n--- MYSTERY COLUMNS ---\n")
    df_m = pd.read_excel(xl, sheet_name='Mystery', nrows=1)
    f.write("\n".join(df_m.columns.astype(str).tolist()))
