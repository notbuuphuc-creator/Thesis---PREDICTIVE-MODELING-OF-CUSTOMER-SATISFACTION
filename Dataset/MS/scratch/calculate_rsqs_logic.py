import pandas as pd
import os
import re

def calculate_rsqs():
    mapping_file = 'RSQS_Mapping_Output_v2.xlsx'
    xl_mapping = pd.ExcelFile(mapping_file)
    
    # Dimensions mapping
    dimensions_data = {}
    for sheet in xl_mapping.sheet_names:
        if sheet == 'Tổng hợp': continue
        # Extract Month/Year from sheet name like T10-2025
        match = re.search(r'T(\d{2})-(\d{4})', sheet)
        if not match: continue
        
        month_str = f"{match.group(2)}{match.group(1)}" # e.g. 202510
        df_m = pd.read_excel(xl_mapping, sheet_name=sheet)
        
        # Mapping question to dimension
        q_to_dim = {}
        for _, row in df_m.iterrows():
            dim = row['Chiều RSQS (Dabholkar et al., 1996)']
            q_text = str(row['Nội dung kiểm tra (trích nguyên văn)']).strip()
            if dim and q_text:
                if dim not in q_to_dim: q_to_dim[dim] = []
                q_to_dim[dim].append(q_text)
        
        dimensions_data[month_str] = q_to_dim

    # List of report files
    report_files = {
        '202510': 'Report CellphoneS 202510.xlsx',
        '202511': 'Report CellphoneS 202511.xlsx',
        '202512': 'Report CellphoneS 202512.xlsx',
        '202601': 'Report CellphoneS 202601_update 0207.xlsx',
        '202602': 'Report CellphoneS 202602.xlsx',
        '202603': 'Report CellphoneS 202603.xlsx'
    }

    writer = pd.ExcelWriter('RSQS_Performance_Results.xlsx', engine='xlsxwriter')

    for month_sid, filename in report_files.items():
        if not os.path.exists(filename):
            print(f"File {filename} not found.")
            continue
        
        print(f"Processing {month_sid}...")
        xl_data = pd.ExcelFile(filename)
        
        # Load Plus data
        df_p = pd.read_excel(xl_data, sheet_name='Trade Audit Plus')
        # Find header row if needed (Plus usually has proper header)
        if 'Câu hỏi' not in df_p.columns:
            # Try to find header
            for i, row in df_p.iterrows():
                if any('câu hỏi' in str(val).lower() for val in row):
                    df_p = pd.read_excel(xl_data, sheet_name='Trade Audit Plus', skiprows=i+1)
                    break
        
        # Load Mystery data
        df_m = pd.read_excel(xl_data, sheet_name='Mystery')
        # Mystery often has empty rows at top
        for i, row in df_m.iterrows():
            if any('kpi' in str(val).lower() for val in row):
                df_m = pd.read_excel(xl_data, sheet_name='Mystery', skiprows=i+1)
                break
        
        # Clean columns
        df_p.columns = [str(c).strip() for c in df_p.columns]
        df_m.columns = [str(c).strip() for c in df_m.columns]
        
        # Unify store ID column name
        p_store_col = next((c for c in df_p.columns if 'mã cửa hàng' in c.lower()), 'Mã cửa hàng')
        m_store_col = next((c for c in df_m.columns if 'mã cửa hàng' in c.lower()), 'Mã cửa hàng')
        
        # Question columns
        p_q_col = 'Câu hỏi' if 'Câu hỏi' in df_p.columns else next((c for c in df_p.columns if 'câu hỏi' in c.lower()), None)
        m_q_col = 'KPI' if 'KPI' in df_m.columns else next((c for c in df_m.columns if 'kpi' in c.lower()), None)
        
        # Result columns
        p_res_col = 'Điểm' if 'Điểm' in df_p.columns else next((c for c in df_p.columns if 'điểm' in c.lower()), None)
        m_res_col = 'Scoring' if 'Scoring' in df_m.columns else next((c for c in df_m.columns if 'scoring' in c.lower()), None)

        if not all([p_store_col, m_store_col, p_q_col, m_q_col, p_res_col, m_res_col]):
             print(f"Columns not found in {month_sid}")
             continue

        # Map scores
        # Plus: 1 if Điểm > 0 or Điểm == Target or 'Có'
        # Mystery: 1 if Scoring > 0 or Scoring == 'Pass' or '1'
        
        def standardize_score(val):
            if pd.isna(val): return 0
            s = str(val).strip().lower()
            if s in ['1', '1.0', 'pass', 'đạt', 'có', 'true']: return 1
            try:
                if float(s) > 0: return 1
            except: pass
            return 0

        df_p['Score_Binary'] = df_p[p_res_col].apply(standardize_score)
        df_m['Score_Binary'] = df_m[m_res_col].apply(standardize_score)
        
        # Combine data
        combined_rows = []
        
        q_map = dimensions_data.get(month_sid, {})
        all_questions = []
        for qs in q_map.values(): all_questions.extend(qs)
        all_questions = set(all_questions)

        # Filter and pivot
        df_p_filtered = df_p[df_p[p_q_col].astype(str).str.strip().isin(all_questions)]
        df_m_filtered = df_m[df_m[m_q_col].astype(str).str.strip().isin(all_questions)]
        
        # Group by store and question (handle multiple visits by averaging or maxing?)
        # User said "one row per store per audit visit"
        # Let's take the mean if multiple entries (e.g. subquestions)
        p_pivot = df_p_filtered.groupby([p_store_col, p_q_col])['Score_Binary'].max().unstack()
        m_pivot = df_m_filtered.groupby([m_store_col, m_q_col])['Score_Binary'].max().unstack()
        
        # Merge pivots
        store_results = pd.concat([p_pivot, m_pivot], axis=1)
        # Store results index is Store ID
        
        final_rows = []
        for store_id, row in store_results.iterrows():
            res = {'store_id': store_id}
            for dim, qs in q_map.items():
                dim_qs = [q for q in qs if q in row.index]
                if not dim_qs:
                    res[dim] = None
                else:
                    passed = row[dim_qs].sum()
                    total = len(qs) # Base it on the mapping total
                    res[dim] = round(passed / total, 2)
            final_rows.append(res)
        
        df_output = pd.DataFrame(final_rows)
        # Reorder columns to PA, REL, PI, PS, POL
        dim_cols = [
            "Phương Tiện Hữu Hình (Physical Aspects)",
            "Độ Tin Cậy (Reliability)",
            "Tương Tác Cá Nhân (Personal Interaction)",
            "Giải Quyết Vấn Đề (Problem Solving)",
            "Chính Sách (Policy)"
        ]
        available_cols = ['store_id'] + [c for c in dim_cols if c in df_output.columns]
        df_output = df_output[available_cols]
        
        df_output.to_excel(writer, sheet_name=month_sid, index=False)
    
    writer.close()
    print("Generation complete: RSQS_Performance_Results.xlsx")

if __name__ == "__main__":
    calculate_rsqs()
