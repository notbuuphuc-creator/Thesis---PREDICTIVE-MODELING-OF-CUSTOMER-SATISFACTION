import pandas as pd

def engineer_features():
    file_path = r'd:\Thesis\Dataset\transactions_new.xlsx'
    print(f"Loading data from {file_path}...")
    df = pd.read_excel(file_path)
    
    # Ensure Date is datetime
    df['Date'] = pd.to_datetime(df['Date'])
    
    # Filter for months October to March
    df_filtered = df[df['Date'].dt.month.isin([10, 11, 12, 1, 2, 3])].copy()
    
    # Count occurrences of each 'phuong_thuc' per 'store_id' and per 'month'
    df_filtered['YearMonth'] = df_filtered['Date'].dt.to_period('M').astype(str)
    
    # Using pivot_table to get count (size) of each unique phuong_thuc
    final_features = df_filtered.pivot_table(index=['store_id', 'YearMonth'], 
                                             columns='phuong_thuc', 
                                             aggfunc='size', 
                                             fill_value=0).reset_index()
    
    # Flatten column names
    final_features.columns.name = None
    
    output_path = r'd:\Thesis\Dataset\phuong_thuc_features.csv'
    final_features.to_csv(output_path, index=False)
    print(f"Features saved to {output_path}")
    print("\nSample of engineered features:")
    print(final_features.head())

if __name__ == "__main__":
    engineer_features()
