import openpyxl
import os

file_path = r'G:\test\2015년~2017년도 제품별 판매금액_PQ.xlsx'

def analyze_sheet(sheet):
    print(f"\n--- Analyzing {sheet.title} ---")
    data_rows = list(sheet.values)
    
    header_index = -1
    col_map = {}
    
    # Find header
    for i, row in enumerate(data_rows):
        # Convert row to string to search for keywords safely
        row_str = [str(c) if c is not None else '' for c in row]
        if 'Jan' in row_str and 'Total' in row_str:
            header_index = i
            # Map columns
            for col_idx, cell_value in enumerate(row):
                if cell_value == 'Total':
                    col_map['Total'] = col_idx
                elif cell_value and 'ǰ' in str(cell_value): # The encoding issue for Product. Assuming 2nd column
                    # Based on visual inspection: ('ǰ׷', 'ǰ/Ⱓ', ...) -> Col 1 is likely Product Name
                    pass
            # Fallback for product column if name is garbled
            col_map['Product'] = 1 
            break
    
    if header_index == -1:
        print("Could not find header row.")
        return 0, []

    total_sales = 0
    product_sales = []

    # Iterate data
    for row in data_rows[header_index+1:]:
        if not row[col_map['Product']]: # Skip empty product names
            continue
            
        product_name = row[col_map['Product']]
        try:
            val = row[col_map['Total']]
            if val is None: val = 0
            if isinstance(val, (int, float)):
                sales = float(val)
                product_sales.append((product_name, sales))
                total_sales += sales
        except (ValueError, TypeError):
            continue
            
    # Sort by sales
    product_sales.sort(key=lambda x: x[1], reverse=True)
    
    print(f"Total Sales: {total_sales:,.2f}")
    print("Top 5 Products:")
    for p, s in product_sales[:5]:
        print(f"  {p}: {s:,.2f}")
        
    return total_sales, product_sales

try:
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    grand_total = 0
    
    for sheet_name in ['Y2015', 'Y2016', 'Y2017']:
        if sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            total, _ = analyze_sheet(sheet)
            grand_total += total
            
    print(f"\n=== Grand Total (3 Years): {grand_total:,.2f} ===")

except Exception as e:
    print(f"Error: {e}")
