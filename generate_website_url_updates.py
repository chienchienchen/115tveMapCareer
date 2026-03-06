#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate UPDATE SQL for major_official_web_sites based on update flag
根據更新標記生成 major_official_web_sites 的 UPDATE SQL
"""

from openpyxl import load_workbook

def escape_sql_string(value):
    """Escape single quotes in SQL strings"""
    if value is None or value == '':
        return 'NULL'
    if isinstance(value, str):
        # Escape single quotes by doubling them
        escaped = value.replace("'", "''")
        return f"'{escaped}'"
    return str(value)

def main():
    # Excel file path
    excel_file = '/Users/chien.chen/115tveMapCareer/inputExcel/115統測簡章校系_比對升學就業地圖20260211.xlsx'
    print(f"Loading Excel file: {excel_file}")
    
    # Load workbook
    wb = load_workbook(excel_file, data_only=True)
    
    # Use the specific sheet
    sheet_name = '115校系基本資料_2659筆'
    if sheet_name not in wb.sheetnames:
        print(f"Error: Sheet '{sheet_name}' not found!")
        return
    
    ws = wb[sheet_name]
    print(f"Reading from sheet: {sheet_name}\n")
    
    # Get headers
    headers = [cell.value for cell in ws[1]]
    col_index = {header: idx for idx, header in enumerate(headers)}
    
    # Verify required columns exist
    required_cols = ['2026/2/11 有更新', '系所官網', '簡章科系代碼']
    for col in required_cols:
        if col not in col_index:
            print(f"Error: Required column '{col}' not found!")
            return
    
    print(f"Column indices:")
    print(f"  - 更新標記: {col_index['2026/2/11 有更新']}")
    print(f"  - 系所官網: {col_index['系所官網']}")
    print(f"  - 簡章科系代碼: {col_index['簡章科系代碼']}")
    print()
    
    # Generate UPDATE statements
    sql_statements = []
    skipped = 0
    
    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        # Skip if not marked for update
        update_flag = row[col_index['2026/2/11 有更新']]
        if update_flag != 1:
            skipped += 1
            continue
        
        # Get required fields
        major_official_web_sites = row[col_index['系所官網']]
        enrollment_major_no = row[col_index['簡章科系代碼']]
        
        # Skip if essential data is missing
        if not enrollment_major_no:
            print(f"Warning: Row {row_num} has update flag but missing enrollment_major_no")
            continue
        
        # Build UPDATE statement (only update major_official_web_sites)
        sql = f"""UPDATE stud_tve_enrollment_school_major_info
SET major_official_web_sites = {escape_sql_string(major_official_web_sites)}
WHERE enrollment_year = 115 AND enrollment_major_no = {enrollment_major_no};"""
        
        sql_statements.append(sql)
    
    # Write to output file
    output_file = '/Users/chien.chen/115tveMapCareer/update_website_urls_20260211.sql'
    with open(output_file, 'w', encoding='utf-8') as f:
        for sql in sql_statements:
            f.write(sql + '\n\n')
    
    print(f"{'='*60}")
    print(f"Generated {len(sql_statements)} UPDATE statements")
    print(f"Skipped {skipped} records (not marked for update)")
    print(f"Output file: {output_file}")
    print(f"{'='*60}")
    
    # Show first 3 examples
    if sql_statements:
        print("\n--- First 3 statements preview ---")
        for sql in sql_statements[:3]:
            print(sql)
            print()

if __name__ == '__main__':
    main()
