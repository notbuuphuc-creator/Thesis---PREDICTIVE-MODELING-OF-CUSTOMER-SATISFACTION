import pandas as pd
import numpy as np
import os
import re
import warnings

warnings.filterwarnings('ignore')

ROOT = r"c:\Claude code\MS"
MAPPING_FILE = os.path.join(ROOT, "RSQS_Dimension_Mapping.csv")

# Vietnamese Keyword Dictionary for Dimensions
# This makes it "easy to recognize" and aligns with Vietnamese report files
DIM_KEYWORDS = {
    "Physical Aspects": ["vệ sinh", "vệ sinh cửa hàng", "vệ sinh bàn", "posm", "bảng biển", "trưng bày", "móc treo", "vỉ phụ kiện", "vệ sinh máy", "cleanliness"],
    "Reliability": ["sptt", "sản phẩm tập trung", "target", "doanh số", "thực đạt", "trả góp", "installment", "ưu đãi", "b2s", "voucher", "apple", "macbook", "samsung", "s26", "hòa mạng", "sim", "kho", "warehouse"],
    "Personal Interaction": ["dắt xe", "đón khách", "mở cửa", "chào khách", "quản lí", "trực sàn", "tư vấn", "chủ động", "zalo", "số điện thoại", "xin thông tin", "phone", "greeting", "lanyard", "name badge"],
    "Problem Solving": ["giá", "price", "so sánh", "đối thủ", "hoàng hà", "fpt", "xử lý", "từ chối", "hesitation", "ngại", "do dự"],
    "Policy": ["s-business", "sbiz", "smember", "đổi trả", "thu cũ", "đổi mới", "trade-in", "hssv", "sinh viên", "học sinh", "quy định", "policy"]
}

def clean_val(x):
    if pd.isna(x): return np.nan
    s = str(x).strip().upper()
    if s in ['CÓ', 'ĐẠT', 'YES', 'TRUE', '1', '1.0', 'TICK BOX']: return 1
    if s in ['KHÔNG', 'KHÔNG ĐẠT', 'NO', 'FALSE', '0', '0.0']: return 0
    try:
        val = float(str(x).replace(',', '.'))
        # Logic: If it's a score like 4/5 or 8/10, we want a percentage.
        # But usually scoring is binary at the item level.
        return 1 if val >= 0.8 else 0
    except:
        return np.nan

def find_correct_header(df_raw):
    for i, row in df_raw.iterrows():
        row_str = " ".join([str(v) for v in row.values]).lower()
        if "kpi" in row_str or "mã cửa hàng" in row_str or "câu hỏi" in row_str:
            return i
    return -1

def get_best_df(xl, sheet_name):
    try:
        df_raw = pd.read_excel(xl, sheet_name=sheet_name, nrows=20, header=None)
        h_idx = find_correct_header(df_raw)
        if h_idx == -1: return pd.DataFrame()
        df = pd.read_excel(xl, sheet_name=sheet_name, header=h_idx)
        df.columns = [str(c).lower().strip() for c in df.columns]
        return df
    except:
        return pd.DataFrame()

def find_col(cols, priorities):
    for p in priorities:
        p = p.lower()
        for c in cols:
            if p == c: return c
    for p in priorities:
        p = p.lower()
        for c in cols:
            if p in c:
                if p == 'điểm' and 'thang điểm' in c: continue
                if p == 'câu hỏi' and ('mã' in c or 'phụ' in c): continue
                return c
    return None

def process_file(m_id, m_label, mapping_df):
    if m_id.startswith("202"):
        filename = f"Report CellphoneS {m_id}.xlsx"
        if m_id == "202601":
            if os.path.exists(os.path.join(ROOT, "Report CellphoneS 202601_update 0207.xlsx")):
                filename = "Report CellphoneS 202601_update 0207.xlsx"
    else:
        filename = f"Report CellphoneS {m_id}.xlsx"
        
    path = os.path.join(ROOT, filename)
    if not os.path.exists(path): return pd.DataFrame()
    
    print(f"Opening {path} for {m_label}...")
    xl = pd.ExcelFile(path)
    
    # Load Sheets
    def prep_df(df, pk, pv):
        if df.empty: return None, None, None, None, None
        s_col = find_col(df.columns, ["mã cửa hàng", "shop", "mã"])
        if not s_col: return None, None, None, None, None
        df = df[df[s_col].astype(str).str.contains('CPS', na=False, case=False)]
        df[s_col] = df[s_col].astype(str).str.strip().str.upper()
        k_col = find_col(df.columns, pk)
        v_col = find_col(df.columns, pv)
        t_col = find_col(df.columns, ["target", "điểm chuẩn"])
        if k_col: df[k_col] = df[k_col].astype(str).str.lower()
        return df, s_col, k_col, v_col, t_col

    df_m, s_m, k_m, v_m, _ = prep_df(get_best_df(xl, 'Mystery'), ["kpi", "hạng mục"], ["scoring", "kết quả", "trả lời"])
    df_p, s_p, k_p, v_p, t_p = prep_df(get_best_df(xl, 'Trade Audit Plus'), ["câu hỏi chính", "câu hỏi"], ["thực đạt", "điểm đạt", "điểm"])
    df_t, s_t, k_t, v_t, _ = prep_df(get_best_df(xl, 'Trade Audit'), ["kpi"], ["result", "kết quả", "scoring"])

    all_shops = set()
    if df_m is not None: all_shops.update(df_m[s_m].unique())
    if df_p is not None: all_shops.update(df_p[s_p].unique())
    if df_t is not None: all_shops.update(df_t[s_t].unique())
    
    all_shops = sorted(list(all_shops))
    results = {shop: {d: [] for d in DIM_KEYWORDS.keys()} for shop in all_shops}

    for shop in all_shops:
        rows_m = df_m[df_m[s_m] == shop] if df_m is not None else pd.DataFrame()
        rows_p = df_p[df_p[s_p] == shop] if df_p is not None else pd.DataFrame()
        rows_t = df_t[df_t[s_t] == shop] if df_t is not None else pd.DataFrame()
        
        for dim, keywords in DIM_KEYWORDS.items():
            regex_kw = "|".join(keywords)
            
            # Search across all 3 sheets for this dimension's keywords
            # Trade Audit (Operational)
            if not rows_t.empty and k_t and v_t:
                match = rows_t[rows_t[k_t].str.contains(regex_kw, na=False, regex=True)]
                if not match.empty:
                    val = match[v_t].apply(clean_val).mean()
                    if not pd.isna(val): results[shop][dim].append(1 if val >= 0.5 else 0)
            
            # Mystery (Behavioral)
            if not rows_m.empty and k_m and v_m:
                match = rows_m[rows_m[k_m].str.contains(regex_kw, na=False, regex=True)]
                if not match.empty:
                    val = match[v_m].apply(clean_val).mean()
                    if not pd.isna(val): results[shop][dim].append(1 if val >= 0.5 else 0)
            
            # Plus (Knowledge)
            if not rows_p.empty and k_p and v_p:
                match = rows_p[rows_p[k_p].str.contains(regex_kw, na=False, regex=True)]
                if not match.empty:
                    scores = pd.to_numeric(match[v_p], errors='coerce')
                    if t_p:
                        targets = pd.to_numeric(match[t_p], errors='coerce')
                        passed = (scores >= targets).astype(float)
                    else:
                        passed = (scores >= 0.8).astype(float)
                    val = passed.mean()
                    if not pd.isna(val): results[shop][dim].append(1 if val >= 0.5 else 0)

    rows = []
    for shop, dims in results.items():
        row = {'Shop': shop, 'Month': m_label}
        has_val = False
        for dim, vals in dims.items():
            if vals:
                # Calculate percentage as 0.78 instead of 78.0
                row[f"{dim[:3].upper()}_score"] = round(sum(vals) / len(vals), 2)
                has_val = True
            else:
                row[f"{dim[:3].upper()}_score"] = np.nan
        if has_val: rows.append(row)
    return pd.DataFrame(rows)

def final_run():
    months = [
        ("202510", "Oct-2025"), 
        ("202511", "Nov-2025"), 
        ("202512", "Dec-2025"),
        ("202601", "Jan-2026"),
        ("202602", "Feb-2026"),
        ("202603", "Mar-2026")
    ]
    dfs = []
    for m_id, m_label in months:
        df = process_file(m_id, m_label, None) # Mapping passed as None because we use keywords
        if not df.empty: 
            print(f"Collected {len(df)} shops for {m_label}")
            dfs.append(df)
    
    if not dfs:
        print("No data collected.")
        return
    
    full_data = pd.concat(dfs, ignore_index=True)
    full_data['MonthOrder'] = full_data['Month'].map({m[1]: i+1 for i, m in enumerate(months)})
    
    shops = full_data['Shop'].unique()
    grid = pd.MultiIndex.from_product([shops, [1,2,3,4,5,6]], names=['Shop', 'MonthOrder']).to_frame(index=False)
    grid['Month'] = grid['MonthOrder'].map({i+1: m[1] for i, m in enumerate(months)})
    
    final_df = pd.merge(grid, full_data, on=['Shop', 'MonthOrder', 'Month'], how='left')
    final_df = final_df.sort_values(['Shop', 'MonthOrder'])
    
    print("Interpolating missing values...")
    score_cols = [c for c in final_df.columns if c.endswith("_score")]
    for col in score_cols:
        final_df[col] = final_df.groupby('Shop')[col].transform(lambda x: x.interpolate(limit_direction='both'))
    
    final_df = final_df.rename(columns={
        "PHY_score": "PA_score", "REL_score": "REL_score", "PER_score": "PI_score", "PRO_score": "PS_score", "POL_score": "POL_score"
    })
    
    final_df = final_df[['Shop', 'Month', 'PA_score', 'REL_score', 'PI_score', 'PS_score', 'POL_score']]
    final_df.to_csv(os.path.join(ROOT, "RSQS_Final_Report_CellphoneS_v2.csv"), index=False, encoding='utf-8-sig')
    print(f"Success! Final report saved with {len(final_df)} rows.")

if __name__ == "__main__":
    final_run()
