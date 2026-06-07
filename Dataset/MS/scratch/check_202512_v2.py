import pandas as pd
file = 'Report CellphoneS 202512.xlsx'
xl = pd.ExcelFile(file)
with open('scratch/check_202512_utf8.txt', 'w', encoding='utf-8') as f:
    f.write(f"Sheets: {xl.sheet_names}\n")
    df_p = pd.read_excel(xl, sheet_name='Trade Audit Plus', nrows=1)
    f.write(f"Plus cols: {df_p.columns.tolist()}\n")
    df_m = pd.read_excel(xl, sheet_name='Mystery', nrows=1)
    f.write(f"Mystery cols: {df_m.columns.tolist()}\n")
