import pandas as pd
import glob
import os

def main():
    try:
        # Load mapping AM/RSM
        print("Loading AM/RSM mappings...")
        df_old = pd.read_excel('Tổng quan Trade Audit Miền Nam.xlsx', sheet_name='Chi tiết Shop Trade Audit', header=1)
        mapping = df_old[['MÃ CỬA HÀNG', 'RSM', 'AM']].drop_duplicates().dropna(subset=['RSM', 'AM'], how='all')
        mapping = mapping.set_index('MÃ CỬA HÀNG')
        mapping_dict_rsm = mapping['RSM'].to_dict()
        mapping_dict_am = mapping['AM'].to_dict()

        output_rows = []
        files = ['Report CellphoneS 202510.xlsx', 'Report CellphoneS 202511.xlsx', 'Report CellphoneS 202512.xlsx']
        
        for file in files:
            print(f"Processing {file}...")
            filename = os.path.basename(file)
            date_str = filename.replace('Report CellphoneS ', '').replace('.xlsx', '')
            year = date_str[:4]
            month = str(int(date_str[4:]))
            month_year = f"{month}/{year}"
            
            df = pd.read_excel(file, sheet_name='Trade Audit')
            
            # Filter for DTV / CPS
            if 'Hệ thống ' in df.columns:
                df = df[df['Hệ thống '].astype(str).str.strip() == 'CPS']
            elif 'Hệ thống' in df.columns:
                df = df[df['Hệ thống'].astype(str).str.strip() == 'CPS']
                
            # Standardize result column
            df['Result_mapped'] = df['Result'].astype(str).str.strip().str.capitalize()
            
            # Group by shop
            for shop_id, group in df.groupby('Mã cửa hàng'):
                if pd.isna(shop_id):
                    continue
                
                mien_mode = group['Miền'].mode()
                mien = mien_mode.iloc[0] if not mien_mode.empty else None
                
                # Calculate % Đạt TB
                valid_overall = group['Result_mapped'].isin(['Yes', 'No']).sum()
                yes_overall = (group['Result_mapped'] == 'Yes').sum()
                pct_dat_tb = yes_overall / valid_overall if valid_overall > 0 else 0
                
                row = {
                    'THÁNG/NĂM': month_year,
                    'MIỀN': mien,
                    'RSM': mapping_dict_rsm.get(shop_id, None),
                    'AM': mapping_dict_am.get(shop_id, None),
                    'MÃ CỬA HÀNG': shop_id,
                    '%ĐẠT TB': pct_dat_tb
                }
                
                error_subcats = {
                    'Bảng giá điện tử': '%LỖI: Bảng giá điện tử',
                    'Lỗi cơ bản': '%LỖI: Lỗi cơ bản',
                    'Lỗi trưng bày': '%LỖI: Lỗi trưng bày',
                    'Lỗi POSM': '%LỖI: Lỗi POSM',
                    'Lỗi vận hành': '%LỖI: Lỗi vận hành',
                    'Vách PK tư vấn': '%LỖI: Vách PK tư vấn'
                }
                
                for subcat, col_name in error_subcats.items():
                    sub_group = group[group['Sub-category'].astype(str).str.strip() == subcat]
                    valid_sub = sub_group['Result_mapped'].isin(['Yes', 'No']).sum()
                    no_sub = (sub_group['Result_mapped'] == 'No').sum()
                    pct_loi = no_sub / valid_sub if valid_sub > 0 else 0
                    row[col_name] = pct_loi
                    
                output_rows.append(row)

        out_df = pd.DataFrame(output_rows)
        
        # Write to excel
        print("Writing to excel...")
        title = 'PHÂN TÍCH CHI TIẾT TRADE AUDIT THEO SHOP'
        output_file = 'Phan_tich_Shop_Calculated.xlsx'
        
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            out_df.to_excel(writer, index=False, startrow=1, sheet_name='Phân tích Shop')
            worksheet = writer.sheets['Phân tích Shop']
            worksheet.cell(row=1, column=1, value=title)
            
        print("Successfully created 'Phan_tich_Shop_Calculated.xlsx'")
        
    except Exception as e:
        print(f"Error occurred: {e}")

if __name__ == '__main__':
    main()
