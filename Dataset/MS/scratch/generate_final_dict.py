import pandas as pd
import re
import os
import json
import pprint

# Load data
df_q = pd.read_csv("scratch/final_exact_questions.csv")
df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")

# Standardize months
month_map_inv = {
    'Oct-2025': '10/2025', 'Nov-2025': '11/2025', 'Dec-2025': '12/2025',
    'Jan-2026': '01/2026', 'Feb-2026': '02/2026', 'Mar-2026': '03/2026'
}
df_map['Month_Std'] = df_map['Month'].map(month_map_inv)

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
    m, y = month.split('/')
    mm = m
    yy = y[2:]
    
    final_data[month_key] = {
        "plus_sheet": f"CPS {mm}{yy}_TRADE AUDIT+",
        "mystery_sheet": f"Mystery_CpS T{int(mm)}",
        "dimensions": {}
    }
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
                    questions = matches['Question'].unique().tolist()
                    for q in questions:
                        # Find answers if Trade Audit Plus
                        if source_key == "Trade Audit Plus":
                            # For TA Plus, the mapping usually needs both the question and the specific answer being checked
                            # But user said "exact questions kpis mentioned in the Audit Store files"
                            # I will include both to be safe or just the question if that's what XLOOKUP needs.
                            # Often XLOOKUP is done on the Question string.
                            dim_items.append({"stt": stt, "noi_dung": q, "nguon": source_key})
                            stt += 1
                        else:
                            dim_items.append({"stt": stt, "noi_dung": q, "nguon": source_key})
                            stt += 1
                else:
                    # No exact match by ID in this month's file
                    # Fallback to summary from mapping CSV
                    topic = str(m_row['Topic / Group Label'])
                    dim_items.append({"stt": stt, "noi_dung": topic, "nguon": source_key})
                    stt += 1
            else:
                topic = str(m_row['Topic / Group Label'])
                dim_items.append({"stt": stt, "noi_dung": topic, "nguon": source_key})
                stt += 1
        
        # Deduplicate and sort
        seen = set()
        unique_items = []
        for item in dim_items:
            if item['noi_dung'] not in seen:
                unique_items.append(item)
                seen.add(item['noi_dung'])
        
        final_data[month_key]["dimensions"][dim_viet] = unique_items

# --- Inheritance Logic for Month 2 (Feb 2026) from Month 1 (Jan 2026) ---
feb = "Tháng 02/2026"
jan = "Tháng 01/2026"

for dim_viet in dim_map_key.values():
    if not final_data[feb]["dimensions"][dim_viet] or all("(Chưa có dữ liệu)" in str(x['noi_dung']) for x in final_data[feb]["dimensions"][dim_viet]):
        final_data[feb]["dimensions"][dim_viet] = final_data[jan]["dimensions"][dim_viet]
    elif len(final_data[feb]["dimensions"][dim_viet]) < 2: # Very few items?
        # Maybe merge? User said "copy it over"
        pass

# Save to file
pp = pprint.PrettyPrinter(indent=4, width=200)
output_str = pp.pformat(final_data)
with open("scratch/final_data_dict.txt", "w", encoding="utf-8") as f:
    f.write(output_str)

print("Final DATA dictionary generated.")
