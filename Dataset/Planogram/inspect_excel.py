import pandas as pd
import glob
import os

def main():
    with open('inspect_out.txt', 'w', encoding='utf-8') as f:
        try:
            # get mapping
            df_old = pd.read_excel('Tổng quan Trade Audit Miền Nam.xlsx', sheet_name='Chi tiết Shop Trade Audit', header=1)
            mapping = df_old[['MÃ CỬA HÀNG', 'RSM', 'AM']].drop_duplicates().dropna(subset=['RSM', 'AM'], how='all')
            mapping = mapping.set_index('MÃ CỬA HÀNG')
            f.write(f"Mapping size: {len(mapping)}\n")
            f.write(f"{mapping.head()}\n")
        except Exception as e:
            f.write(str(e) + "\n")

if __name__ == '__main__':
    main()
