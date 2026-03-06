#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Debug Excel file structure
"""

from openpyxl import load_workbook

excel_file = '/Users/chien.chen/115tveMapCareer/inputExcel/115統測簡章校系_比對升學就業地圖.xlsx'
wb = load_workbook(excel_file, data_only=True)

print(f"Total sheets: {len(wb.sheetnames)}")
print(f"Sheet names: {wb.sheetnames}")
print()

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"=== Sheet: {sheet_name} ===")
    print(f"Total rows: {ws.max_row}")
    print(f"Total columns: {ws.max_column}")
    print()
    print("First row (headers):")
    headers = [cell.value for cell in ws[1]]
    for i, header in enumerate(headers, 1):
        print(f"  Col {i}: {header}")
    print()
    
    # Print first data row
    if ws.max_row > 1:
        print("First data row:")
        first_row = [cell.value for cell in ws[2]]
        for i, value in enumerate(first_row, 1):
            print(f"  Col {i}: {value}")
