import openpyxl
import os

file_path = r'G:\test\2015년~2017년도 제품별 판매금액_PQ.xlsx'

try:
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    print("Sheet Names:")
    print(wb.sheetnames)
except Exception as e:
    print(f"Error: {e}")
