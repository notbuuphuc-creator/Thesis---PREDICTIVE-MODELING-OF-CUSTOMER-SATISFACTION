import pandas as pd
df = pd.read_excel('RSQS_Mapping_Output_v2.xlsx', sheet_name='T10-2025', nrows=1)
cols = df.columns.tolist()
with open('scratch/mapping_cols.txt', 'w', encoding='utf-8') as f:
    for i, c in enumerate(cols):
        f.write(f"{i}: {c}\n")
