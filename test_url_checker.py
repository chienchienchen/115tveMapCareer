#!/usr/bin/env python3
# Test URL checker with a small sample
from check_website_urls import check_url

# Test a few URLs
test_urls = [
    ('https://www.google.com', '101001', '測試學校1', '測試系所1'),
    ('https://nonexistent-domain-12345.com', '101002', '測試學校2', '測試系所2'),
    ('https://ch.ntust.edu.tw/', '101008', '國立臺灣科技大學', '化學工程系'),
]

print("Testing URL checker...\n")
for url, major_no, school, dept in test_urls:
    result = check_url(url, major_no, school, dept)
    print(f"URL: {result[0]}")
    print(f"Status: {result[1]}")
    print(f"Error: {result[2]}")
    print("-" * 50)
