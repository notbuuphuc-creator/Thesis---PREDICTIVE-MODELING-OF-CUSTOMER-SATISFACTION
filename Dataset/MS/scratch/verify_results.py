import pandas as pd
xl = pd.ExcelFile('RSQS_Performance_Results.xlsx')
for sheet in xl.sheet_names:
    df = pd.read_excel(xl, sheet_name=sheet)
    print(f"Sheet {sheet}: {df.shape[0]} stores, {df.shape[1]} columns")
    print(df.columns.tolist())
