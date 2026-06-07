import pandas as pd
import re
import os
import json

# Load data
df_q = pd.read_csv("scratch/extracted_detailed_questions.csv")
df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")

# Standardize months
month_map = {
    'Oct-2025': '10/2025', 'Nov-2025': '11/2025', 'Dec-2025': '12/2025',
    'Jan-2026': '01/2026', 'Feb-2026': '02/2026', 'Mar-2026': '03/2026'
}
df_map['Month_Std'] = df_map['Month'].map(month_map)

dimensions = [
    "Phương Tiện Hữu Hình (Physical Aspects)",
    "Độ Tin Cậy (Reliability)",
    "Tương Tác Cá Nhân (Personal Interaction)",
    "Giải Quyết Vấn Đề (Problem Solving)",
    "Chính Sách (Policy)",
]

dim_map_key = {
    "Physical Aspects": "Phương Tiện Hữu Hình (Physical Aspects)",
    "Reliability": "Độ Tin Cậy (Reliability)",
    "Personal Interaction": "Tương Tác Cá Nhân (Personal Interaction)",
    "Problem Solving": "Giải Quyết Vấn Đề (Problem Solving)",
    "Policy": "Chính Sách (Policy)"
}

def extract_id(label):
    if pd.isna(label): return None
    match = re.search(r'\(([^)]+)\)', str(label))
    if match:
        return re.split(r'[,;]', match.group(1))[0].strip().split(' ')[0]
    return None

df_map['ExtractedID'] = df_map['Topic / Group Label'].apply(extract_id)

final_data = {}

months_to_process = ['10/2025', '11/2025', '12/2025', '01/2026', '02/2026', '03/2026']

for month in months_to_process:
    month_key = f"Tháng {month}"
    
    # Sheet names (guessing based on file list or common pattern)
    m, y = month.split('/')
    mm = m
    yy = y[2:]
    
    final_data[month_key] = {
        "plus_sheet": f"CPS {mm}{yy}_TRADE AUDIT+",
        "mystery_sheet": f"Mystery_CpS T{int(mm)}",
        "dimensions": {}
    }
    
    # Correction for Oct sheet names if different
    if mm == '10':
        final_data[month_key]["plus_sheet"] = "CPS 1025_TRADE AUDIT+"
        final_data[month_key]["mystery_sheet"] = "Mystery_CpS T10"

    for dim_eng, dim_viet in dim_map_key.items():
        mappings = df_map[(df_map['RSQS Dimension'] == dim_eng) & (df_map['Month_Std'] == month)]
        
        dim_items = []
        stt = 1
        for _, m_row in mappings.iterrows():
            m_id = m_row['ExtractedID']
            m_source = m_row['Source']
            source_key = "Trade Audit Plus" if "Plus" in m_source else "Mystery"
            
            if m_id:
                matches = df_q[(df_q['Month'] == month) & (df_q['Source'] == source_key) & (df_q['ID'].str.contains(m_id, na=False, case=False))]
                if not matches.empty:
                    # Collect all related sub-questions/answers for this ID
                    contents = matches['FullContent'].unique().tolist()
                    for c in contents:
                        dim_items.append({"stt": stt, "noi_dung": c, "nguon": source_key})
                        stt += 1
                else:
                    # Inherit from previous if empty and instruction says so
                    # But for now, just use the summary if nothing found
                    topic = str(m_row['Topic / Group Label'])
                    if "copied from" not in topic.lower():
                         dim_items.append({"stt": stt, "noi_dung": topic, "nguon": source_key})
                         stt += 1
            else:
                topic = str(m_row['Topic / Group Label'])
                dim_items.append({"stt": stt, "noi_dung": topic, "nguon": source_key})
                stt += 1
        
        final_data[month_key]["dimensions"][dim_viet] = dim_items

# Print as Python dictionary string
import pprint
pp = pprint.PrettyPrinter(indent=4, width=200)
output_str = pp.pformat(final_data)

with open("scratch/data_dict.txt", "w", encoding="utf-8") as f:
    f.write(output_str)

print("DATA dictionary generated in scratch/data_dict.txt")
