import openpyxl
import os

file_path = r'c:\Users\Lenovo\Downloads\meetily-mainAS\MoM Format_T&D Plant.xlsx'
if not os.path.exists(file_path):
    print(f"Error: {file_path} not found")
    exit(1)

try:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet = wb.active
    print(f"Sheet Name: {sheet.title}")
    
    # Iterate through first 50 rows
    for row in sheet.iter_rows(max_row=50, values_only=True):
        # Filter out empty rows
        if any(cell is not None for cell in row):
            print(row)
except Exception as e:
    print(f"Error reading Excel: {e}")
