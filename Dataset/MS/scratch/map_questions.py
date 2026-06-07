import pandas as pd
import re
import os

# Load the extracted questions
df_q = pd.read_csv("scratch/extracted_questions.csv")

# Load the dimension mapping
df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")

# Standardize months in df_map to match df_q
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
months = ['10/2025', '11/2025', '12/2025', '01/2026', '02/2026', '03/2026']

def extract_id(label):
    match = re.search(r'\(([^)]+)\)', str(label))
    if match:
        return match.group(1).split(',')[0].split(' ')[0].strip() # Take first ID if multiple
    return None

df_map['ExtractedID'] = df_map['Topic / Group Label'].apply(extract_id)

result_data = []

for dim in dimensions:
    dim_row = {'Dimension': dim}
    for month in months:
        # Find mapping for this dim and month
        mappings = df_map[(df_map['RSQS Dimension'] == dim) & (df_map['Month'] == month)]
        
        month_questions = []
        for _, m_row in mappings.iterrows():
            m_id = m_row['ExtractedID']
            m_source = m_row['Source']
            
            # Find in extracted questions
            if m_id:
                # Direct ID match
                matches = df_q[(df_q['Month'] == month) & (df_q['Source'] == m_source) & (df_q['ID'].str.contains(m_id, na=False, case=False))]
                if not matches.empty:
                    # Filter unique questions
                    qs = matches['Question'].unique().tolist()
                    month_questions.extend(qs)
            else:
                # No ID, maybe keyword or topic match from CSV Summary
                # Actually, many TA questions don't have IDs. 
                # Let's see if we can find them by category or keyword in Topic Label
                summary = str(m_row['Topic / Group Label']).lower()
                # Keyword matching is risky, but let's try if it's empty
                if not month_questions:
                    # Just look for overlapping keywords
                    keywords = [k for k in summary.split(' ') if len(k) > 4]
                    for k in keywords:
                        matches = df_q[(df_q['Month'] == month) & (df_q['Source'] == m_source) & (df_q['Question'].str.contains(k, na=False, case=False))]
                        if not matches.empty:
                            qs = matches['Question'].unique().tolist()
                            month_questions.extend(qs)
                            break
        
        # Remove duplicates
        month_questions = list(dict.fromkeys(month_questions))
        
        # If still empty, use previous month logic
        if not month_questions:
            # We'll fill this in a second pass to handle chaining
            dim_row[month] = None
        else:
            dim_row[month] = "\n- ".join(month_questions)
            if not dim_row[month].startswith("- "):
                dim_row[month] = "- " + dim_row[month]
                
    result_data.append(dim_row)

df_result = pd.DataFrame(result_data)

# Second pass: Fill missing from previous months
for i, row in df_result.iterrows():
    for m_idx, month in enumerate(months):
        if pd.isna(row[month]) or row[month] is None:
            # Look back
            for prev_idx in range(m_idx - 1, -1, -1):
                prev_month = months[prev_idx]
                if pd.notna(row[prev_month]) and row[prev_month] is not None:
                    df_result.at[i, month] = row[prev_month] + " (Kế thừa từ " + prev_month + ")"
                    break

# Final polish: If still empty (e.g. Oct is empty), look forward? User said take from previous, so if 10/2025 is empty we might have an issue.
# But 10/2025 usually has most.

# Translate dimensions to Vietnamese as requested
dim_translation = {
    "Physical Aspects": "Cơ sở vật chất / Hình ảnh",
    "Reliability": "Độ tin cậy / Kiến thức",
    "Personal Interaction": "Tương tác cá nhân / Thái độ",
    "Problem Solving": "Giải quyết vấn đề",
    "Policy": "Chính sách / Quy định"
}
df_result['Dimension'] = df_result['Dimension'].map(dim_translation)

# Save to Excel
output_file = "Remapping_Questions_Audit_Store.xlsx"
df_result.to_excel(output_file, index=False)
print(f"Result saved to {output_file}")
