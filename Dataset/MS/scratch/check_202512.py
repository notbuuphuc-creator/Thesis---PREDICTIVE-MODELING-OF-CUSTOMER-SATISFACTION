import pandas as pd
file = 'Report CellphoneS 202512.xlsx'
xl = pd.ExcelFile(file)
print("Sheets:", xl.sheet_names)
df_p = pd.read_excel(xl, sheet_name='Trade Audit Plus', nrows=5)
print("Plus cols:", df_p.columns.tolist())
df_m = pd.read_excel(xl, sheet_name='Mystery', nrows=5)
print("Mystery cols:", df_m.columns.tolist())
