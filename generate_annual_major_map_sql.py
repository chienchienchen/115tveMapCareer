#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate INSERT SQL statements for stud_tve_annual_major_map table
從 Excel 檔案生成 stud_tve_annual_major_map 的 INSERT SQL 語句
"""

from openpyxl import load_workbook

def main():
    # Load Excel file
    excel_file = '/Users/chien.chen/115tveMapCareer/inputExcel/115統測簡章校系_比對升學就業地圖.xlsx'
    print(f"Loading Excel file: {excel_file}")
    wb = load_workbook(excel_file, data_only=True)
    
    # Sheet 1: 115對比114年(2659筆) - Main data source
    sheet_115vs114 = '115對比114年(2659筆)'
    if sheet_115vs114 not in wb.sheetnames:
        print(f"Error: Sheet '{sheet_115vs114}' not found!")
        return
    
    ws_115vs114 = wb[sheet_115vs114]
    print(f"Reading main data from sheet: {sheet_115vs114}")
    
    # Sheet 2: 114對比113年(2714筆) - For lookup
    sheet_114vs113 = '114對比113年(2714筆)'
    if sheet_114vs113 not in wb.sheetnames:
        print(f"Error: Sheet '{sheet_114vs113}' not found!")
        return
    
    ws_114vs113 = wb[sheet_114vs113]
    print(f"Reading lookup data from sheet: {sheet_114vs113}")
    
    # Get headers for sheet 115vs114
    headers_115 = [cell.value for cell in ws_115vs114[1]]
    col_index_115 = {header: idx for idx, header in enumerate(headers_115)}
    
    print(f"Columns in {sheet_115vs114}: {headers_115}")
    
    # Get headers for sheet 114vs113
    headers_114 = [cell.value for cell in ws_114vs113[1]]
    col_index_114 = {header: idx for idx, header in enumerate(headers_114)}
    
    print(f"Columns in {sheet_114vs113}: {headers_114}")
    
    # Build lookup dictionary: program_code_114 -> program_code_113
    # This is used to find two_year_ago_major_no
    lookup_114_to_113 = {}
    
    for row in ws_114vs113.iter_rows(min_row=2, values_only=True):
        program_code_114 = row[col_index_114['program_code_114']]
        program_code_113 = row[col_index_114['program_code_113']]
        
        if program_code_114:
            # Store the mapping
            if program_code_114 not in lookup_114_to_113:
                lookup_114_to_113[program_code_114] = program_code_113
    
    print(f"\nBuilt lookup table with {len(lookup_114_to_113)} mappings from 114 to 113")
    
    # Generate INSERT statements
    sql_statements = []
    
    for row in ws_115vs114.iter_rows(min_row=2, values_only=True):
        # Skip empty rows
        if not any(row):
            continue
        
        # Extract data
        program_code_115 = row[col_index_115['program_code_115']]
        program_code_114 = row[col_index_115['program_code_114']]
        
        if not program_code_115:
            continue
        
        # Field 1: enrollment_year (fixed value)
        enrollment_year = 115
        
        # Field 2: enrollment_major_no (from program_code_115)
        enrollment_major_no = program_code_115
        
        # Field 3: last_year_major_no (from program_code_114, NULL if "NEW")
        if program_code_114 and str(program_code_114).strip().upper() == 'NEW':
            last_year_major_no = 'NULL'
        elif program_code_114:
            last_year_major_no = str(program_code_114)
        else:
            last_year_major_no = 'NULL'
        
        # Field 4: two_year_ago_major_no (lookup from 114->113 mapping)
        if program_code_114 and str(program_code_114).strip().upper() != 'NEW':
            # Try to find in lookup table
            if program_code_114 in lookup_114_to_113:
                two_year_ago = lookup_114_to_113[program_code_114]
                # Check if the value is valid (not None, not empty, not "NEW")
                if two_year_ago and str(two_year_ago).strip().upper() != 'NEW':
                    two_year_ago_major_no = str(two_year_ago)
                else:
                    two_year_ago_major_no = 'NULL'
            else:
                two_year_ago_major_no = 'NULL'
        else:
            two_year_ago_major_no = 'NULL'
        
        # Field 5: three_year_ago_major_no (not provided in requirement, set to NULL)
        three_year_ago_major_no = 'NULL'
        
        # Generate INSERT statement
        sql = f"""INSERT INTO stud_tve_annual_major_map 
(enrollment_year, enrollment_major_no, last_year_major_no, two_year_ago_major_no, three_year_ago_major_no)
VALUES ({enrollment_year}, {enrollment_major_no}, {last_year_major_no}, {two_year_ago_major_no}, {three_year_ago_major_no});"""
        
        sql_statements.append(sql)
    
    # Write to file
    output_file = '/Users/chien.chen/115tveMapCareer/insert_stud_tve_annual_major_map.sql'
    with open(output_file, 'w', encoding='utf-8') as f:
        for sql in sql_statements:
            f.write(sql + '\n\n')
    
    print(f"\nGenerated {len(sql_statements)} INSERT statements")
    print(f"Output file: {output_file}")
    
    # Print first 3 statements as preview
    print("\n--- First 3 statements preview ---")
    for sql in sql_statements[:3]:
        print(sql)
        print()

if __name__ == '__main__':
    main()
