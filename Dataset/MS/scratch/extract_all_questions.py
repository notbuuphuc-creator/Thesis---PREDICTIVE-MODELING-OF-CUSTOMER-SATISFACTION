import pandas as pd
import os
import re

def get_month_year(filename):
    # Extracts MMyyyy or MM202x
    match = re.search(r'(\d{2})(\d{4})', filename)
    if match:
        return f"{match.group(1)}/{match.group(2)}"
    return "Unknown"

files = [
    "Copy of Audit Store_102025.xlsx",
    "Audit Store_112025 (1).xlsx",
    "Audit Store_122025 (3).xlsx",
    "Audit Store_012026 (3).xlsx",
    "Audit Store_022026 (2).xlsx",
    "Audit Store_032026 (3).xlsx"
]

all_data = []

for file in files:
    if not os.path.exists(file):
        continue
    
    my = get_month_year(file)
    print(f"Processing {file} ({my})...")
    xl = pd.ExcelFile(file)
    sheets = xl.sheet_names
    
    # Check Mystery Sheets
    mystery_sheet = next((s for s in sheets if 'mystery' in s.lower() and ('t' in s.lower() or 'cps' in s.lower())), None)
    if mystery_sheet:
        try:
            df = pd.read_excel(xl, sheet_name=mystery_sheet)
            # Find headers
            header_row = 0
            for i, row in df.iterrows():
                if any('nội dung check' in str(val).lower() for val in row):
                    header_row = i
                    break
            df = pd.read_excel(xl, sheet_name=mystery_sheet, skiprows=header_row + 1)
            # Find columns
            cols = df.columns.tolist()
            q_col = next((c for c in cols if 'kpi' in str(c).lower() or 'mục check' in str(c).lower()), None)
            id_col = next((c for c in cols if 'mã' in str(c).lower()), None)
            cat_col = next((c for c in cols if 'nội dung' in str(c).lower()), None)
            
            if q_col:
                for _, row in df.iterrows():
                    q_text = str(row[q_col])
                    if q_text and q_text != 'nan' and q_text.strip():
                        all_data.append({
                            'Month': my,
                            'Source': 'Mystery Shopper',
                            'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                            'Category': str(row[cat_col]) if cat_col and pd.notna(row[cat_col]) else None,
                            'Question': q_text.strip()
                        })
        except Exception as e:
            print(f"Error mystery: {e}")

    # Check Trade Audit Plus Sheets
    plus_sheet = next((s for s in sheets if 'plus' in s.lower() or 'audit+' in s.lower()), None)
    if plus_sheet:
        try:
            df = pd.read_excel(xl, sheet_name=plus_sheet)
            header_row = 0
            for i, row in df.iterrows():
                if any('câu hỏi chính' in str(val).lower() for val in row):
                    header_row = i
                    break
            df = pd.read_excel(xl, sheet_name=plus_sheet, skiprows=header_row + 1)
            cols = df.columns.tolist()
            q_col = next((c for c in cols if 'câu hỏi chính' in str(c).lower()), None)
            id_col = next((c for c in cols if 'mã' in str(c).lower()), None)
            cat_col = next((c for c in cols if 'loại câu hỏi' in str(c).lower()), None)
            
            if q_col:
                for _, row in df.iterrows():
                    q_text = str(row[q_col])
                    # For TA Plus, sometimes the question is repeated for multiple answers (sub-rows)
                    # We should probably keep unique ones or group them
                    if q_text and q_text != 'nan' and q_text.strip():
                        all_data.append({
                            'Month': my,
                            'Source': 'Trade Audit Plus',
                            'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                            'Category': str(row[cat_col]) if cat_col and pd.notna(row[cat_col]) else None,
                            'Question': q_text.strip()
                        })
        except Exception as e:
            print(f"Error plus: {e}")

    # Check Trade Audit Sheets
    ta_sheet = next((s for s in sheets if 'trade audit' in s.lower() and 'plus' not in s.lower()), None)
    if ta_sheet:
        try:
            df = pd.read_excel(xl, sheet_name=ta_sheet)
            header_row = 0
            for i, row in df.iterrows():
                if any('kpi' in str(val).lower() for val in row):
                    header_row = i
                    break
            df = pd.read_excel(xl, sheet_name=ta_sheet, skiprows=header_row + 1)
            cols = df.columns.tolist()
            q_col = next((c for c in cols if 'kpi' in str(c).lower()), None)
            cat_col = next((c for c in cols if 'category' in str(c).lower()), None)
            
            if q_col:
                for _, row in df.iterrows():
                    q_text = str(row[q_col])
                    if q_text and q_text != 'nan' and q_text.strip():
                        all_data.append({
                            'Month': my,
                            'Source': 'Trade Audit',
                            'ID': None,
                            'Category': str(row[cat_col]) if cat_col and pd.notna(row[cat_col]) else None,
                            'Question': q_text.strip()
                        })
        except Exception as e:
            print(f"Error ta: {e}")

df_all = pd.DataFrame(all_data)
df_all.to_csv("scratch/extracted_questions.csv", index=False, encoding="utf-8-sig")
print(f"Total questions extracted: {len(df_all)}")
