import pandas as pd
import os
import re

def calculate_rsqs():
    mapping_file = 'RSQS_Mapping_Output_v2.xlsx'
    xl_mapping = pd.ExcelFile(mapping_file)
    
    dimensions_data = {}
    for sheet in xl_mapping.sheet_names:
        if sheet == 'Tổng hợp': continue
        match = re.search(r'T(\d{2})-(\d{4})', sheet)
        if not match: continue
        
        month_str = f"{match.group(2)}{match.group(1)}"
        df_m = pd.read_excel(xl_mapping, sheet_name=sheet)
        
        q_to_dim = {}
        for _, row in df_m.iterrows():
            dim = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else None
            q_text = str(row.iloc[2]).strip() if pd.notna(row.iloc[2]) else None
            if dim and q_text:
                if dim not in q_to_dim: q_to_dim[dim] = []
                q_to_dim[dim].append(q_text)
        
        dimensions_data[month_str] = q_to_dim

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
        if not os.path.exists(filename): continue
        
        print(f"Processing {month_sid}...")
        xl_data = pd.ExcelFile(filename)
        
        # Trade Audit Plus
        df_p = pd.read_excel(xl_data, sheet_name='Trade Audit Plus')
        if not any('câu hỏi' in str(c).lower() for c in df_p.columns):
            for i, row in df_p.iterrows():
                if any('câu hỏi' in str(val).lower() for val in row):
                    df_p = pd.read_excel(xl_data, sheet_name='Trade Audit Plus', skiprows=i+1)
                    break
        
        # Mystery
        df_m = pd.read_excel(xl_data, sheet_name='Mystery')
        if not any('kpi' in str(c).lower() for c in df_m.columns):
            for i, row in df_m.iterrows():
                if any('kpi' in str(val).lower() for val in row):
                    df_m = pd.read_excel(xl_data, sheet_name='Mystery', skiprows=i+1)
                    break
        
        df_p.columns = [str(c).strip() for c in df_p.columns]
        df_m.columns = [str(c).strip() for c in df_m.columns]
        
        p_store_col = next((c for c in df_p.columns if 'mã cửa hàng' in c.lower()), 'Mã cửa hàng')
        m_store_col = next((c for c in df_m.columns if 'mã cửa hàng' in c.lower()), 'Mã cửa hàng')
        
        # Robust question column detection
        p_q_col = next((c for c in df_p.columns if 'câu hỏi chính' in c.lower()), 
                      next((c for c in df_p.columns if 'câu hỏi' in c.lower()), None))
        m_q_col = next((c for c in df_m.columns if 'kpi' in c.lower()), None)
        
        # Robust score column detection
        p_res_col = next((c for c in df_p.columns if 'thực đạt' in c.lower()), 
                        next((c for c in df_p.columns if 'điểm' in c.lower()), None))
        m_res_col = next((c for c in df_m.columns if 'scoring' in c.lower()), 
                        next((c for c in df_m.columns if 'điểm' in c.lower()), None))

        if not all([p_store_col, m_store_col, p_q_col, m_q_col, p_res_col, m_res_col]):
             print(f"Skipping {month_sid}: missing columns. P_Q: {p_q_col}, M_Q: {m_q_col}, P_Res: {p_res_col}, M_Res: {m_res_col}")
             continue

        def std_score(val):
            if pd.isna(val) or val == '': return 0
            s = str(val).strip().lower()
            if s in ['1', '1.0', 'pass', 'đạt', 'có', 'v', 'yes']: return 1
            try:
                if float(s) > 0: return 1
            except: pass
            return 0

        df_p['Score_Binary'] = df_p[p_res_col].apply(std_score)
        df_m['Score_Binary'] = df_m[m_res_col].apply(std_score)
        
        q_map = dimensions_data.get(month_sid, {})
        all_qs = [q for qs in q_map.values() for q in qs]
        all_qs_set = set(all_qs)

        df_p_filt = df_p[df_p[p_q_col].astype(str).str.strip().isin(all_qs_set)]
        df_m_filt = df_m[df_m[m_q_col].astype(str).str.strip().isin(all_qs_set)]
        
        p_pivot = df_p_filt.groupby([p_store_col, p_q_col])['Score_Binary'].max().unstack()
        m_pivot = df_m_filt.groupby([m_store_col, m_q_col])['Score_Binary'].max().unstack()
        
        store_results = pd.concat([p_pivot, m_pivot], axis=1)
        
        final_rows = []
        for store_id, row in store_results.iterrows():
            entry = {'store_id': store_id}
            for dim, qs in q_map.items():
                dim_qs_present = [q for q in qs if q in row.index]
                if not qs:
                    entry[dim] = None
                else:
                    passed = row[dim_qs_present].sum() if dim_qs_present else 0
                    total = len(qs)
                    entry[dim] = round(passed / total, 2)
            final_rows.append(entry)
        
        df_out = pd.DataFrame(final_rows)
        if not df_out.empty:
            df_out = df_out.sort_values('store_id')
        df_out.to_excel(writer, sheet_name=month_sid, index=False)
    
    writer.close()
    print("Done.")

if __name__ == "__main__":
    calculate_rsqs()
