import os
import pandas as pd

def run_superstore_pipeline(input_file, output_file):
    print("--- Starting Superstore Sales Automation Pipeline ---")
    
    if not os.path.exists(input_file):
        print(f"Error: Input file '{input_file}' not found.")
        return
    
    print(f"Loading raw data from: {input_file}")
    df = pd.read_csv(input_file)
    
    print("Cleaning data...")
    df.drop_duplicates(inplace=True)
    df.fillna({'Postal Code': 0, 'Customer Name': 'Unknown'}, inplace=True)
    
    if 'Order Date' in df.columns:
        df['Order Date'] = pd.to_datetime(df['Order Date'], errors='coerce')
    if 'Ship Date' in df.columns:
        df['Ship Date'] = pd.to_datetime(df['Ship Date'], errors='coerce')
        
    print("Calculating Business KPIs...")
    total_sales = df['Sales'].sum() if 'Sales' in df.columns else 0
    total_orders = df['Order ID'].nunique() if 'Order ID' in df.columns else 0
    avg_order_value = total_sales / total_orders if total_orders > 0 else 0
    
    print(f"Exporting reports to: {output_file}")
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Cleaned Data', index=False)
        
        kpi_df = pd.DataFrame({
            'Business Metric': ['Total Revenue/Sales', 'Total Unique Orders', 'Average Order Value (AOV)'],
            'Value': [f"${total_sales:,.2f}", total_orders, f"${avg_order_value:,.2f}"]
        })
        kpi_df.to_excel(writer, sheet_name='Executive Summary', index=False)
        
        if 'Category' in df.columns:
            df.groupby('Category')['Sales'].sum().reset_index().to_excel(writer, sheet_name='Sales by Category', index=False)
        if 'Region' in df.columns:
            df.groupby('Region')['Sales'].sum().reset_index().to_excel(writer, sheet_name='Sales by Region', index=False)
        if 'Segment' in df.columns:
            df.groupby('Segment')['Sales'].sum().reset_index().to_excel(writer, sheet_name='Sales by Segment', index=False)
        
    print("--- Pipeline Completed Successfully! ---")

if __name__ == "__main__":
    INPUT_FILE = 'superstore.csv' 
    OUTPUT_FILE = 'Superstore_Final_Report.xlsx'
    run_superstore_pipeline(INPUT_FILE, OUTPUT_FILE)