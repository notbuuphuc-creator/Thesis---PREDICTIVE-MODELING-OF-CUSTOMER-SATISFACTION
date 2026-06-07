import pandas as pd
import re
import os

# Load the extracted questions
df_q = pd.read_csv("scratch/extracted_questions.csv")

# Load the dimension mapping
df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")

# Standardize months
month_map = {
    'Oct-2025': '10/2025',
    'Nov-2025': '11/2025',
    'Dec-2025': '12/2025',
    'Jan-2026': '01/2026',
    'Feb-2026': '02/2026',
    'Mar-2026': '03/2026',
    'Apr-2026': '04/2026'
}
df_map['Month'] = df_map['Month'].map(month_map)

# List of dimensions
dimensions = ["Physical Aspects", "Reliability", "Personal Interaction", "Problem Solving", "Policy"]
months = ['10/2025', '11/2025', '12/2025', '01/2026', '02/2026', '03/2026', '04/2026']

def extract_id(label):
    if pd.isna(label): return None
    match = re.search(r'\(([^)]+)\)', str(label))
    if match:
        # Split by comma or semicolon and take first
        ids = re.split(r'[,;]', match.group(1))
        return ids[0].strip().split(' ')[0]
    return None

df_map['ExtractedID'] = df_map['Topic / Group Label'].apply(extract_id)

result_data = []

for dim in dimensions:
    dim_row = {'Dimension': dim}
    for month in months:
        mappings = df_map[(df_map['RSQS Dimension'] == dim) & (df_map['Month'] == month)]
        
        month_questions = []
        for _, m_row in mappings.iterrows():
            m_id = m_row['ExtractedID']
            m_source = m_row['Source']
            
            if m_id:
                # Direct ID match in df_q
                matches = df_q[(df_q['Month'] == month) & (df_q['Source'] == m_source) & (df_q['ID'].str.contains(m_id, na=False, case=False))]
                if not matches.empty:
                    qs = matches['Question'].unique().tolist()
                    month_questions.extend(qs)
                else:
                    # If no match for this month, but we have the ID, it might be inherited in the mapping itself?
                    # Let's try to find this ID in ANY previous month
                    matches_any = df_q[(df_q['Source'] == m_source) & (df_q['ID'].str.contains(m_id, na=False, case=False))]
                    if not matches_any.empty:
                        # Get latest available
                        latest_q = matches_any.sort_values('Month', ascending=False).iloc[0]['Question']
                        month_questions.append(latest_q + " (Kế thừa từ tháng trước)")

            # If still nothing, use the Summary from df_map as a placeholder or search text
            if not month_questions and pd.notna(m_row['Topic / Group Label']):
                summary = str(m_row['Topic / Group Label'])
                if 'copied from' in summary.lower():
                    # Explicit copy instruction in the mapping
                    month_questions.append(summary)
        
        # Remove duplicates and clean
        month_questions = list(dict.fromkeys([q for q in month_questions if q]))
        
        if not month_questions:
            dim_row[month] = None
        else:
            dim_row[month] = "\n".join([f"• {q}" for q in month_questions])
                
    result_data.append(dim_row)

df_result = pd.DataFrame(result_data)

# Inheritance pass (if a month has absolutely nothing for a dimension)
for i, row in df_result.iterrows():
    for m_idx, month in enumerate(months):
        if pd.isna(row[month]) or row[month] is None or row[month] == "":
            for prev_idx in range(m_idx - 1, -1, -1):
                prev_month = months[prev_idx]
                if pd.notna(row[prev_month]) and row[prev_month] != "":
                    df_result.at[i, month] = row[prev_month] + "\n(Kế thừa/Mashup từ " + prev_month + ")"
                    break

# Final forward pass for Oct if empty (unlikely but safe)
for i, row in df_result.iterrows():
    if pd.isna(row[months[0]]):
        for next_idx in range(1, len(months)):
            if pd.notna(row[months[next_idx]]):
                df_result.at[i, months[0]] = row[months[next_idx]]
                break

# Vietnamese Translation
dim_translation = {
    "Physical Aspects": "Cơ sở vật chất / Vệ sinh / POSM",
    "Reliability": "Độ tin cậy / Kiến thức nghiệp vụ & CTKM",
    "Personal Interaction": "Tương tác cá nhân / Thái độ phục vụ",
    "Problem Solving": "Kỹ năng xử lý tình huống",
    "Policy": "Chính sách / Quy trình / Smember"
}
df_result['Dimension'] = df_result['Dimension'].map(dim_translation)

# Rename columns to Vietnamese
col_translation = {
    "Dimension": "Chiều đánh giá (Dimension)",
    "10/2025": "Tháng 10/2025",
    "11/2025": "Tháng 11/2025",
    "12/2025": "Tháng 12/2025",
    "01/2026": "Tháng 01/2026",
    "02/2026": "Tháng 02/2026",
    "03/2026": "Tháng 03/2026",
    "04/2026": "Tháng 04/2026"
}
df_result.rename(columns=col_translation, inplace=True)

# Save to Excel with formatting
output_file = "Remapping_Questions_Audit_Store_v2.xlsx"
writer = pd.ExcelWriter(output_file, engine='xlsxwriter')
df_result.to_excel(writer, index=False, sheet_name='Remapping')

workbook = writer.book
worksheet = writer.sheets['Remapping']

# Formats
header_format = workbook.add_format({
    'bold': True,
    'text_wrap': True,
    'valign': 'top',
    'fg_color': '#D7E4BC',
    'border': 1
})

cell_format = workbook.add_format({
    'text_wrap': True,
    'valign': 'top',
    'border': 1
})

# Apply formatting
for col_num, value in enumerate(df_result.columns.values):
    worksheet.write(0, col_num, value, header_format)
    if col_num == 0:
        worksheet.set_column(col_num, col_num, 30, cell_format)
    else:
        worksheet.set_column(col_num, col_num, 40, cell_format)

writer.close()
print(f"Final result saved to {output_file}")
