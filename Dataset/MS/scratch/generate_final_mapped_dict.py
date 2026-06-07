import pandas as pd
import re
import os
import pprint

# Standardized months and their respective files
MONTHS = {
    '10/2025': 'Copy of Audit Store_102025.xlsx',
    '11/2025': 'Audit Store_112025 (1).xlsx',
    '12/2025': 'Audit Store_122025 (3).xlsx',
    '01/2026': 'Audit Store_012026 (3).xlsx',
    '02/2026': 'Audit Store_022026 (2).xlsx',
    '03/2026': 'Audit Store_032026 (3).xlsx'
}

DIM_MAP_KEY = {
    "Physical Aspects": "Phương Tiện Hữu Hình (Physical Aspects)",
    "Reliability": "Độ Tin Cậy (Reliability)",
    "Personal Interaction": "Tương Tác Cá Nhân (Personal Interaction)",
    "Problem Solving": "Giải Quyết Vấn Đề (Problem Solving)",
    "Policy": "Chính Sách (Policy)"
}

# Extensive translation dictionary for fallback labels in the CSV
TRANSLATIONS = {
    "Store cleanliness — no clutter on consultation tables": "Vệ sinh cửa hàng — Không để đồ đạc bừa bãi trên bàn tư vấn",
    "Focused product list knowledge — SPTT": "Kiến thức về danh mục sản phẩm trọng tâm — SPTT",
    "Target & actual — SPTT + revenue": "Chỉ tiêu và thực đạt — SPTT + doanh thu (cá nhân & cửa hàng)",
    "Installment 0% iPhone": "Chính sách trả góp 0% iPhone",
    "iPhone new promo benefits": "Các ưu đãi khuyến mãi iPhone mới",
    "Laptop B2S promo benefits": "Các ưu đãi khuyến mãi Laptop B2S",
    "Purchase voucher program": "Chương trình Voucher mua hàng",
    "iPhone promo knowledge delivered to customer": "Kiến thức khuyến mãi iPhone tư vấn cho khách hàng",
    "Proactive motorbike parking & door greeting": "Chủ động dắt xe và chào hỏi tại cửa",
    "Proactive needs inquiry upon entry": "Chủ động hỏi thăm nhu cầu của khách hàng khi vừa vào",
    "Manager active and present on floor": "Quản lý hiện diện và chủ động hỗ trợ trên sàn",
    "Re-engagement when customer compares competitor price": "Tiếp cận lại khi khách hàng so sánh giá đối thủ",
    "Requests phone/Zalo when customer leaves": "Xin số điện thoại/Zalo khi khách hàng ra về mà chưa mua",
    "Handles Hoang Ha Mobile price comparison": "Xử lý khi khách so sánh giá với Hoàng Hà Mobile",
    "Handles customer hesitation": "Xử lý khi khách hàng còn do dự, băn khoăn",
    "Clarifies buy-first-trade-later 3-day policy": "Làm rõ chính sách mua trước thu cũ sau trong vòng 3 ngày",
    "Follow-up call/Zalo after customer leaves": "Gọi điện/nhắn tin Zalo follow-up sau khi khách rời đi",
    "S-Student eligibility, registration process": "Điều kiện tham gia S-Student, quy trình đăng ký và hồ sơ",
    "Trade-in upgrade program": "Chương trình Thu cũ đổi mới — định giá và trợ giá",
    "HSSV laptop scenario": "Kịch bản tư vấn Laptop HSSV",
    "HSSV FPT price objection": "Xử lý từ chối về giá so với FPT đối với Laptop HSSV",
    "S-Business program": "Chương trình S-Business — đăng ký, hồ sơ và quyền lợi",
    "New Apple customer discount": "Ưu đãi khách hàng Apple mới",
    "iPhone 16e network-lock": "Thông tin iPhone 16e khóa mạng (SIM Viettel, cam kết 12 tháng)",
    "DC warehouse": "Chương trình Kho DC — sản phẩm áp dụng, phần thưởng và tốc độ giao hàng",
    "S-Business details delivered to customer": "Thông tin S-Business được tư vấn đầy đủ cho khách",
    "Name badge/lanyard worn": "Nhân viên đeo thẻ tên/dây đeo trong quá trình tiếp khách",
    "Proactive S-Business introduction": "Chủ động giới thiệu S-Business mà không đợi khách hỏi",
    "Explains 12-month Viettel commitment": "Giải thích hệ quả cam kết 12 tháng Viettel khi khách từ chối",
    "Walks customer through SIM lock verification": "Hướng dẫn khách kiểm tra tình trạng khóa mạng trong Cài đặt",
    "Explains early unlock option": "Giải thích phương án mở khóa sớm và đính chính các hiểu lầm",
    "Re-engages hesitant customer": "Tiếp cận lại và nỗ lực giữ chân khách hàng khi họ do dự",
    "Tet campaign phases & content": "Các giai đoạn và nội dung chiến dịch Tết",
    "Flash sale online order rules": "Quy định đặt hàng Flash Sale online",
    "Buy-more-save-more discount tiers": "Các mức giảm giá Mua nhiều giảm sâu",
    "Li xi voucher hunt mechanics": "Cơ chế săn voucher Lì xì trên website",
    "Gift-with-purchase policy": "Chính sách quà tặng kèm khi mua hàng",
    "Smember loyalty tier changes": "Thay đổi phân hạng khách hàng Smember từ tháng 1/2026",
    "Buy-today-trade-tomorrow policy": "Chính sách Mua hôm nay Thu cũ ngày mai",
    "Samsung S26 promotions": "Các chương trình khuyến mãi Samsung S26",
    "NGHIỆP VỤ CƠ BẢN": "Các nghiệp vụ cơ bản tại cửa hàng",
    "NVCB": "Nghiệp vụ cơ bản"
}

def translate_label(label):
    if not isinstance(label, str): return label
    # Remove things in brackets for matching
    clean_label = re.sub(r'\s*\([^)]+\)', '', label).strip()
    for eng, viet in TRANSLATIONS.items():
        if eng.lower() in clean_label.lower():
            return viet
    return label

def clean_text(text):
    if not isinstance(text, str): return text
    return re.sub(r'\s+', ' ', text).strip()

def extract_id(label):
    if pd.isna(label): return None
    match = re.search(r'\(([^)]+)\)', str(label))
    if match:
        parts = re.split(r'[,;-]', match.group(1))
        return parts[0].strip().split(' ')[0]
    return None

df_map = pd.read_csv("RSQS_Dimension_Mapping.csv")
month_map_inv = {
    'Oct-2025': '10/2025', 'Nov-2025': '11/2025', 'Dec-2025': '12/2025',
    'Jan-2026': '01/2026', 'Feb-2026': '02/2026', 'Mar-2026': '03/2026'
}
df_map['Month_Std'] = df_map['Month'].map(month_map_inv)
df_map['ExtractedID'] = df_map['Topic / Group Label'].apply(extract_id)

final_data = {}

for month_std, file_path in MONTHS.items():
    month_label = f"Tháng {month_std}"
    m, y = month_std.split('/')
    mm = m
    yy = y[2:]
    
    final_data[month_label] = {
        "plus_sheet": f"CPS {mm}{yy}_TRADE AUDIT+",
        "mystery_sheet": f"Mystery_CpS T{int(mm)}",
        "dimensions": {v: [] for v in DIM_MAP_KEY.values()}
    }
    if mm == '10':
        final_data[month_label]["plus_sheet"] = "CPS 1025_TRADE AUDIT+"
        final_data[month_label]["mystery_sheet"] = "Mystery_CpS T10"

    print(f"Processing {month_std}...")

    if os.path.exists(file_path):
        xl = pd.ExcelFile(file_path)
        p_sheet = final_data[month_label]["plus_sheet"]
        m_sheet = final_data[month_label]["mystery_sheet"]
        
        df_p = None
        if p_sheet in xl.sheet_names:
            tmp = pd.read_excel(xl, sheet_name=p_sheet)
            hdr_idx = 0
            for i, row in tmp.iterrows():
                if any('câu hỏi chính' in str(val).lower() for val in row):
                    hdr_idx = i
                    break
            df_p = pd.read_excel(xl, sheet_name=p_sheet, skiprows=hdr_idx + 1)
            
        df_m = None
        if m_sheet in xl.sheet_names:
            tmp = pd.read_excel(xl, sheet_name=m_sheet)
            hdr_idx = 0
            for i, row in tmp.iterrows():
                if any('kpi' in str(val).lower() for val in row):
                    hdr_idx = i
                    break
            df_m = pd.read_excel(xl, sheet_name=m_sheet, skiprows=hdr_idx + 1)

        for dim_eng, dim_viet in DIM_MAP_KEY.items():
            relevant_mappings = df_map[(df_map['Month_Std'] == month_std) & (df_map['RSQS Dimension'] == dim_eng)]
            stt = 1
            added_questions = set()

            for _, row_map in relevant_mappings.iterrows():
                m_id = row_map['ExtractedID']
                m_source = "Trade Audit Plus" if "Plus" in str(row_map['Source']) else "Mystery"
                found_exact = False
                
                if m_id:
                    if m_source == "Trade Audit Plus" and df_p is not None:
                        id_col = next((c for c in df_p.columns if 'mã' in str(c).lower()), None)
                        q_col = next((c for c in df_p.columns if 'câu hỏi chính' in str(c).lower()), None)
                        if id_col and q_col:
                            matches = df_p[df_p[id_col].astype(str).str.contains(m_id, na=False, case=False)]
                            for _, match in matches.iterrows():
                                q_text = clean_text(str(match[q_col]))
                                if q_text and q_text not in added_questions:
                                    final_data[month_label]["dimensions"][dim_viet].append({
                                        "stt": stt, "noi_dung": q_text, "nguon": m_source
                                    })
                                    added_questions.add(q_text)
                                    stt += 1
                                    found_exact = True
                    elif m_source == "Mystery" and df_m is not None:
                        id_col = next((c for c in df_m.columns if 'mã' in str(c).lower()), None)
                        q_col = next((c for c in df_m.columns if 'kpi' in str(c).lower()), None)
                        if id_col and q_col:
                            matches = df_m[df_m[id_col].astype(str).str.contains(m_id, na=False, case=False)]
                            for _, match in matches.iterrows():
                                q_text = clean_text(str(match[q_col]))
                                if q_text and q_text not in added_questions:
                                    final_data[month_label]["dimensions"][dim_viet].append({
                                        "stt": stt, "noi_dung": q_text, "nguon": m_source
                                    })
                                    added_questions.add(q_text)
                                    stt += 1
                                    found_exact = True

                if not found_exact:
                    topic = translate_label(str(row_map['Topic / Group Label']))
                    if topic not in added_questions:
                        final_data[month_label]["dimensions"][dim_viet].append({
                            "stt": stt, "noi_dung": topic, "nguon": m_source
                        })
                        added_questions.add(topic)
                        stt += 1

# Inheritance: Month 2 (Feb 02/2026) -> Month 1 (Jan 01/2026)
feb_key = "Tháng 02/2026"
jan_key = "Tháng 01/2026"
for dim in DIM_MAP_KEY.values():
    if jan_key in final_data and feb_key in final_data:
        feb_items = final_data[feb_key]["dimensions"][dim]
        # Only copy if Feb is empty or has NO specific items (only generic titles)
        if not feb_items or len([x for x in feb_items if "NVCB" not in x['noi_dung'] and "nghiệp vụ cơ bản" not in x['noi_dung'].lower()]) == 0:
            final_data[feb_key]["dimensions"][dim] = final_data[jan_key]["dimensions"][dim]

# Final check for any remaining English and force translate
for m_key in final_data:
    for dim in final_data[m_key]["dimensions"]:
        for item in final_data[m_key]["dimensions"][dim]:
            item["noi_dung"] = translate_label(item["noi_dung"])

# Write to file
pp = pprint.PrettyPrinter(indent=4, width=200)
with open("scratch/final_data_mapped.txt", "w", encoding="utf-8") as f:
    f.write(pp.pformat(final_data))

print("Step 1 done: Generated final_data_mapped.txt (FULLY TRANSLATED)")
