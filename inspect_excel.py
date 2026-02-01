import openpyxl
import os

file_path = r'G:\test\2015년~2017년도 제품별 판매금액_PQ.xlsx'

if not os.path.exists(file_path):
    print(f"Error: File not found at {file_path}")
    exit(1)

try:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet = wb.active
    print(f"Sheet Name: {sheet.title}")
    
    rows = list(sheet.iter_rows(values_only=True, max_row=5))
    if rows:
        header = rows[0]
        print("Columns:")
        print(header)
        print("\nFirst 4 data rows:")
        for row in rows[1:]:
            print(row)
    else:
        print("Sheet is empty")
except Exception as e:
    print(f"Error reading Excel file: {e}")
