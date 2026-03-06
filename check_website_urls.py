#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
檢查系所官網連結是否有效
Check if department website URLs are valid
"""

import requests
from openpyxl import load_workbook
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse
import time

# Configuration
TIMEOUT = 10  # seconds
MAX_WORKERS = 10  # parallel requests
USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'

def check_url(url, enrollment_major_no, school_name, department_name):
    """
    Check if a URL is accessible
    Returns: (url, status, error_message, enrollment_major_no, school_name, department_name)
    """
    if not url or url.strip() == '':
        return (url, 'EMPTY', 'URL is empty', enrollment_major_no, school_name, department_name)
    
    # Clean URL
    url = url.strip()
    
    # Add schema if missing
    if not url.startswith(('http://', 'https://')):
        url = 'https://' + url
    
    try:
        # Validate URL format
        parsed = urlparse(url)
        if not parsed.netloc:
            return (url, 'INVALID', 'Invalid URL format', enrollment_major_no, school_name, department_name)
        
        headers = {'User-Agent': USER_AGENT}
        response = requests.get(url, timeout=TIMEOUT, headers=headers, allow_redirects=True)
        
        if response.status_code == 200:
            return (url, 'OK', None, enrollment_major_no, school_name, department_name)
        else:
            return (url, 'ERROR', f'HTTP {response.status_code}', enrollment_major_no, school_name, department_name)
    
    except requests.exceptions.Timeout:
        return (url, 'TIMEOUT', f'Timeout after {TIMEOUT}s', enrollment_major_no, school_name, department_name)
    except requests.exceptions.ConnectionError:
        return (url, 'CONNECTION_ERROR', 'Connection failed', enrollment_major_no, school_name, department_name)
    except requests.exceptions.SSLError:
        return (url, 'SSL_ERROR', 'SSL certificate error', enrollment_major_no, school_name, department_name)
    except requests.exceptions.TooManyRedirects:
        return (url, 'REDIRECT_ERROR', 'Too many redirects', enrollment_major_no, school_name, department_name)
    except Exception as e:
        return (url, 'UNKNOWN_ERROR', str(e), enrollment_major_no, school_name, department_name)

def main():
    # Load Excel file
    excel_file = '/Users/chien.chen/115tveMapCareer/inputExcel/115統測簡章校系_比對升學就業地圖.xlsx'
    print(f"Loading Excel file: {excel_file}")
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
    
    # Check required columns
    required_cols = ['系所官網', '簡章科系代碼', 'school_name', 'department_name']
    for col in required_cols:
        if col not in col_index:
            print(f"Error: Column '{col}' not found in Excel!")
            return
    
    # Collect URLs to check
    url_tasks = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        url = row[col_index['系所官網']] if col_index.get('系所官網') is not None else None
        enrollment_major_no = row[col_index['簡章科系代碼']]
        school_name = row[col_index['school_name']]
        department_name = row[col_index['department_name']]
        
        if url:  # Only check non-empty URLs
            url_tasks.append((url, enrollment_major_no, school_name, department_name))
    
    print(f"Found {len(url_tasks)} URLs to check")
    print(f"Checking URLs with {MAX_WORKERS} parallel workers...\n")
    
    # Check URLs in parallel
    results = {
        'OK': [],
        'ERROR': [],
        'TIMEOUT': [],
        'CONNECTION_ERROR': [],
        'SSL_ERROR': [],
        'REDIRECT_ERROR': [],
        'INVALID': [],
        'EMPTY': [],
        'UNKNOWN_ERROR': []
    }
    
    start_time = time.time()
    checked = 0
    
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {
            executor.submit(check_url, url, major_no, school, dept): (url, major_no, school, dept)
            for url, major_no, school, dept in url_tasks
        }
        
        for future in as_completed(futures):
            url, status, error, major_no, school, dept = future.result()
            results[status].append((url, error, major_no, school, dept))
            checked += 1
            
            # Progress indicator
            if checked % 50 == 0:
                elapsed = time.time() - start_time
                rate = checked / elapsed if elapsed > 0 else 0
                print(f"Progress: {checked}/{len(url_tasks)} URLs checked ({rate:.1f} URLs/sec)")
    
    elapsed = time.time() - start_time
    print(f"\n✓ Finished checking {len(url_tasks)} URLs in {elapsed:.1f} seconds\n")
    
    # Generate report
    output_file = '/Users/chien.chen/115tveMapCareer/broken_urls_report.txt'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write("=" * 80 + "\n")
        f.write("系所官網連結檢查報告\n")
        f.write("Department Website URL Validation Report\n")
        f.write("=" * 80 + "\n\n")
        
        # Summary
        f.write("📊 Summary\n")
        f.write("-" * 80 + "\n")
        f.write(f"Total URLs checked: {len(url_tasks)}\n")
        f.write(f"✓ Valid URLs: {len(results['OK'])}\n")
        f.write(f"✗ Broken URLs: {len(url_tasks) - len(results['OK'])}\n\n")
        
        for status in ['ERROR', 'TIMEOUT', 'CONNECTION_ERROR', 'SSL_ERROR', 'REDIRECT_ERROR', 'INVALID', 'UNKNOWN_ERROR']:
            if results[status]:
                f.write(f"  - {status}: {len(results[status])}\n")
        
        f.write("\n" + "=" * 80 + "\n\n")
        
        # Detailed broken URLs
        if len(url_tasks) - len(results['OK']) > 0:
            f.write("🔴 Broken/Invalid URLs\n")
            f.write("-" * 80 + "\n\n")
            
            for status in ['ERROR', 'TIMEOUT', 'CONNECTION_ERROR', 'SSL_ERROR', 'REDIRECT_ERROR', 'INVALID', 'UNKNOWN_ERROR']:
                if results[status]:
                    f.write(f"## {status} ({len(results[status])} URLs)\n\n")
                    for url, error, major_no, school, dept in sorted(results[status], key=lambda x: x[2]):
                        f.write(f"科系代碼: {major_no}\n")
                        f.write(f"學校: {school}\n")
                        f.write(f"系所: {dept}\n")
                        f.write(f"URL: {url}\n")
                        f.write(f"錯誤: {error}\n")
                        f.write("-" * 80 + "\n")
                    f.write("\n")
        
        # Valid URLs (optional, commented out to reduce file size)
        # f.write("\n" + "=" * 80 + "\n\n")
        # f.write("✓ Valid URLs\n")
        # f.write("-" * 80 + "\n\n")
        # for url, _, major_no, school, dept in sorted(results['OK'], key=lambda x: x[2]):
        #     f.write(f"{major_no} | {school} - {dept}\n")
        #     f.write(f"  {url}\n\n")
    
    print(f"Report saved to: {output_file}\n")
    
    # Print summary to console
    print("=" * 80)
    print("📊 Summary")
    print("-" * 80)
    print(f"Total URLs checked: {len(url_tasks)}")
    print(f"✓ Valid URLs: {len(results['OK'])} ({len(results['OK'])/len(url_tasks)*100:.1f}%)")
    print(f"✗ Broken URLs: {len(url_tasks) - len(results['OK'])} ({(len(url_tasks) - len(results['OK']))/len(url_tasks)*100:.1f}%)")
    print()
    
    for status in ['ERROR', 'TIMEOUT', 'CONNECTION_ERROR', 'SSL_ERROR', 'REDIRECT_ERROR', 'INVALID', 'UNKNOWN_ERROR']:
        if results[status]:
            print(f"  - {status}: {len(results[status])}")
    
    print("=" * 80)

if __name__ == '__main__':
    main()
