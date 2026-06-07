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

# RSQS dimensions mapping
df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")
month_map_inv = {
    'Oct-2025': '10/2025', 'Nov-2025': '11/2025', 'Dec-2025': '12/2025',
    'Jan-2026': '01/2026', 'Feb-2026': '02/2026', 'Mar-2026': '03/2026'
}
df_map['Month_Std'] = df_map['Month'].map(month_map_inv)

def extract_id(label):
    if pd.isna(label): return None
    match = re.search(r'\(([^)]+)\)', str(label))
    if match:
        return re.split(r'[,;]', match.group(1))[0].strip().split(' ')[0]
    return None

df_map['ExtractedID'] = df_map['Topic / Group Label'].apply(extract_id)

for file in files:
    if not os.path.exists(file): continue
    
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
            # In Mystery, the exact KPI is likely in the 'KPI' column or similar
            q_col = next((c for c in cols if str(c).lower() == 'kpi'), None)
            id_col = next((c for c in cols if 'mã' in str(c).lower()), None)
            
            if q_col:
                for _, row in df.iterrows():
                    q_text = str(row[q_col])
                    if q_text and q_text != 'nan' and q_text.strip():
                        all_extracted_detailed.append({
                            'Month': my, 'Source': 'Mystery', 'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                            'Question': q_text.strip()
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
            
            for _, row in df.iterrows():
                m_q = str(row[main_q_col]) if main_q_col and pd.notna(row[main_q_col]) else ""
                s_q = str(row[sub_q_col]) if sub_q_col and pd.notna(row[sub_q_col]) else ""
                ans = str(row[ans_col]) if ans_col and pd.notna(row[ans_col]) else ""
                
                if m_q and m_q != 'nan':
                    all_extracted_detailed.append({
                        'Month': my, 'Source': 'Trade Audit Plus', 'ID': str(row[id_col]) if id_col and pd.notna(row[id_col]) else None,
                        'Question': m_q.strip(), 'Answer': ans.strip() if ans and ans != 'nan' else None
                    })
        except: pass

df_res = pd.DataFrame(all_extracted_detailed)
df_res.to_csv("scratch/final_exact_questions.csv", index=False, encoding="utf-8-sig")
