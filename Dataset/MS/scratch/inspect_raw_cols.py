import pandas as pd
import os

file_oct = 'Report CellphoneS 202510.xlsx'
xl = pd.ExcelFile(file_oct)

print("--- TRADE AUDIT PLUS COLUMNS ---")
df_p = pd.read_excel(xl, sheet_name='Trade Audit Plus', nrows=1)
print(df_p.columns.tolist())

print("\n--- MYSTERY COLUMNS ---")
df_m = pd.read_excel(xl, sheet_name='Mystery', nrows=1)
print(df_m.columns.tolist())
