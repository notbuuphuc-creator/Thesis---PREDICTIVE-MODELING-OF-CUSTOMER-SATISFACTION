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

all_extracted_detailed = []

for file in files:
    if not os.path.exists(file):
        continue
    
    my = get_month_year(file)
    xl = pd.ExcelFile(file)
    sheets = xl.sheet_names
    
    # Mystery Shopper
    mystery_sheet = next((s for s in sheets if 'mystery' in s.lower() and ('t' in s.lower() or 'cps' in s.lower())), None)
    if mystery_sheet:
        try:
            df = pd.read_excel(xl, sheet_name=mystery_sheet)
            header_row = 0
            for i, row in df.iterrows():
                if any('nội dung check' in str(val).lower() for val in row):
                    header_row = i
                    break
            df = pd.read_excel(xl, sheet_name=mystery_sheet, skiprows=header_row + 1)
            cols = df.columns.tolist()
            q_col = next((c for c in cols if 'kpi' in str(c).lower() or 'mục check' in str(c).lower()), None)
            id_col = next((c for c in cols if 'mã' in str(c).lower()), None)
            
            if q_col:
                for _, row in df.iterrows():
                    q_text = str(row[q_col])
                    if q_text and q_text != 'nan' and q_text.strip():
                        all_extracted_detailed.append({
                            'Month': my,
                            'Source': 'Mystery',
                            'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                            'Question': q_text.strip(),
                            'FullContent': q_text.strip()
                        })
        except: pass

    # Trade Audit Plus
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
            main_q_col = next((c for c in cols if 'câu hỏi chính' in str(c).lower()), None)
            sub_q_col = next((c for c in cols if 'câu hỏi phụ' in str(c).lower()), None)
            ans_col = next((c for c in cols if 'câu trả lời' in str(c).lower()), None)
            id_col = next((c for c in cols if 'mã' in str(c).lower()), None)
            
            curr_main = ""
            for _, row in df.iterrows():
                m_q = str(row[main_q_col]) if main_q_col and pd.notna(row[main_q_col]) else ""
                if m_q and m_q != 'nan':
                    curr_main = m_q
                
                s_q = str(row[sub_q_col]) if sub_q_col and pd.notna(row[sub_q_col]) else ""
                ans = str(row[ans_col]) if ans_col and pd.notna(row[ans_col]) else ""
                
                content = f"\"{curr_main}\""
                if s_q and s_q != 'nan':
                    content += f" ({s_q})"
                if ans and ans != 'nan':
                    content += f" → \"{ans}\""
                
                if curr_main:
                    all_extracted_detailed.append({
                        'Month': my,
                        'Source': 'Trade Audit Plus',
                        'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                        'Question': curr_main,
                        'FullContent': content
                    })
        except: pass

pd.DataFrame(all_extracted_detailed).to_csv("scratch/extracted_detailed_questions.csv", index=False, encoding="utf-8-sig")
