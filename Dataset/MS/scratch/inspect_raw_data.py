import pandas as pd
import os

file_oct = 'Report CellphoneS 202510.xlsx'
xl = pd.ExcelFile(file_oct)

with open('scratch/raw_cols_utf8_v3.txt', 'w', encoding='utf-8') as f:
    f.write("--- TRADE AUDIT PLUS PREVIEW ---\n")
    df_p = pd.read_excel(xl, sheet_name='Trade Audit Plus', nrows=5)
    f.write(df_p.to_string())
    
    f.write("\n\n--- MYSTERY PREVIEW ---\n")
    df_m = pd.read_excel(xl, sheet_name='Mystery', nrows=5)
    f.write(df_m.to_string())
