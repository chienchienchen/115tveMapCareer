#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate UPDATE SQL statements based on Excel data
"""

try:
    from openpyxl import load_workbook
except ImportError:
    print("Installing openpyxl...")
    import subprocess
    subprocess.check_call(['pip3', 'install', 'openpyxl'])
    from openpyxl import load_workbook

def get_region_code(city):
    """Map city to region code"""
    region_map = {
        '台北市': 1, '臺北市': 1, '新北市': 1, '基隆市': 1,
        '桃園市': 2, '新竹市': 2, '新竹縣': 2, '苗栗縣': 2,
        '台中市': 3, '臺中市': 3, '彰化縣': 3, '南投縣': 3,
        '雲林縣': 4, '嘉義縣': 4, '嘉義市': 4, '台南市': 4, '臺南市': 4,
        '高雄市': 5, '屏東縣': 5, '屏東市': 5, '金門縣': 5, '澎湖縣': 5,
        '宜蘭縣': 6, '花蓮縣': 6, '台東縣': 6, '臺東縣': 6, '臺東市': 6
    }
    return region_map.get(city)

def get_school_type_code(school_type):
    """Map school type to code (私立=1, 公立=2)"""
    if school_type == '私立':
        return 1
    elif school_type == '公立':
        return 2
    return None

def escape_sql_string(value):
    """Escape single quotes in SQL strings"""
    if value is None or value == '':
        return 'NULL'
    if isinstance(value, str):
        escaped = value.replace("'", "''")
        return f"'{escaped}'"
    return str(value)

def main():
    # Load the Excel file with data_only=True to get calculated values
    excel_file = '/Users/chien.chen/115tveMapCareer/inputExcel/115統測簡章校系_比對升學就業地圖.xlsx'
    wb = load_workbook(excel_file, data_only=True)
    
    # Use the specific sheet name
    sheet_name = '115校系基本資料_2659筆'
    if sheet_name not in wb.sheetnames:
        print(f"Error: Sheet '{sheet_name}' not found in Excel file!")
        print(f"Available sheets: {wb.sheetnames}")
        return
    
    ws = wb[sheet_name]
    print(f"Reading from sheet: {sheet_name}")
    
    # Get headers
    headers = [cell.value for cell in ws[1]]
    print(f"Found columns: {headers}\n")
    
    # Create column index mapping
    col_index = {header: idx for idx, header in enumerate(headers)}
    
    # Generate UPDATE SQL statements
    sql_statements = []
    
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        # Skip empty rows
        if not any(row):
            continue
        
        # Extract data from Excel
        enrollment_major_no = row[col_index.get('簡章科系代碼')] if '簡章科系代碼' in col_index else None
        school_no = row[col_index.get('104學校代碼')] if '104學校代碼' in col_index else None
        major_no = row[col_index.get('104科系代碼')] if '104科系代碼' in col_index else None
        registration = row[col_index.get('註冊率')] if '註冊率' in col_index else None
        major_official_web_sites = row[col_index.get('系所官網')] if '系所官網' in col_index else None
        school_type_text = row[col_index.get('公/私立')] if '公/私立' in col_index else None
        city = row[col_index.get('縣市')] if '縣市' in col_index else None
        
        # Skip if enrollment_major_no is missing
        if not enrollment_major_no:
            continue
        
        # Convert school type
        school_type = get_school_type_code(school_type_text)
        
        # Get region code from city
        region = get_region_code(city) if city else None
        
        # Build UPDATE statement
        update_parts = []
        
        # Handle school_no - convert "無資料" to NULL
        if school_no is not None:
            if str(school_no).strip() == '無資料':
                update_parts.append(f"school_no = NULL")
            else:
                update_parts.append(f"school_no = {school_no}")
        
        # Handle major_no - convert "無資料" to NULL
        if major_no is not None:
            if str(major_no).strip() == '無資料':
                update_parts.append(f"major_no = NULL")
            else:
                update_parts.append(f"major_no = {major_no}")
        
        # Handle registration - convert "無資料" to 0, and round to nearest integer
        if registration is not None:
            if str(registration).strip() == '無資料':
                update_parts.append(f"registration = 0")
            else:
                # Round to nearest integer
                rounded_registration = round(float(registration))
                update_parts.append(f"registration = {rounded_registration}")
        
        if major_official_web_sites:
            update_parts.append(f"major_official_web_sites = {escape_sql_string(major_official_web_sites)}")
        
        if school_type is not None:
            update_parts.append(f"school_type = {school_type}")
        
        if city:
            update_parts.append(f"city = {escape_sql_string(city)}")
        
        if region is not None:
            update_parts.append(f"region = {region}")
        
        # Generate SQL only if there are fields to update
        if update_parts:
            sql = f"""UPDATE stud_tve_enrollment_school_major_info
SET {', '.join(update_parts)}
WHERE enrollment_year = 115 AND enrollment_major_no = {enrollment_major_no};"""
            sql_statements.append(sql)
    
    # Write to output file
    output_file = '/Users/chien.chen/115tveMapCareer/update_stud_tve_enrollment.sql'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write("-- UPDATE statements for stud_tve_enrollment_school_major_info\n")
        f.write("-- Generated from 115統測簡章校系_比對升學就業地圖.xlsx\n\n")
        f.write('\n\n'.join(sql_statements))
    
    print(f"Generated {len(sql_statements)} UPDATE statements")
    print(f"Output file: {output_file}")
    
    # Print first 3 statements as preview
    print("\n--- First 3 statements preview ---")
    for sql in sql_statements[:3]:
        print(sql)
        print()

if __name__ == '__main__':
    main()
