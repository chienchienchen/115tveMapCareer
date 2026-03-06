---
name: Excel to Database SQL Generator
description: Generate UPDATE and INSERT SQL statements from Excel files for database updates, with data validation and quality checks
---

# Excel to Database SQL Generator Skill

This skill guides you through generating SQL statements (UPDATE and INSERT) from Excel data for database updates, including cross-sheet lookups, data validation, and URL checking.

## When to Use This Skill

Use this skill when you need to:
- Generate SQL statements from Excel spreadsheet data
- Update database tables with bulk data from Excel
- Create historical mapping relationships across years
- Validate data quality (e.g., check URLs, handle missing values)
- Handle special values like "無資料", "NEW", or null entries

## Overview

This skill covers three main capabilities:

1. **UPDATE SQL Generation** - Create UPDATE statements for existing records
2. **INSERT SQL Generation** - Create INSERT statements with cross-sheet lookups
3. **Data Quality Validation** - Check URLs and data integrity

## Step-by-Step Process

### Phase 1: Environment Setup and Analysis

#### 1.1 Install Required Packages

```bash
pip3 install --break-system-packages openpyxl requests
```

**Key Packages**:
- `openpyxl`: Excel file reading (supports .xlsx format)
- `requests`: URL validation (if needed)

#### 1.2 Analyze Excel File Structure

Create a debug tool first to understand the Excel structure:

```python
from openpyxl import load_workbook

excel_file = 'path/to/file.xlsx'
wb = load_workbook(excel_file, data_only=True)  # Important: data_only=True

print(f"Sheet names: {wb.sheetnames}")

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"\n=== {sheet_name} ===")
    print(f"Rows: {ws.max_row}, Columns: {ws.max_column}")
    
    # Print headers
    headers = [cell.value for cell in ws[1]]
    print(f"Headers: {headers}")
```

**Critical Points**:
- Always use `data_only=True` to read calculated values, not formulas
- Explicitly specify sheet names - don't rely on `wb.active`
- Check for multiple sheets in the workbook

### Phase 2: UPDATE SQL Generation

#### 2.1 Define Field Mappings

Create a clear mapping between Excel columns and database fields:

| Database Column | Excel Column | Transformation Rule |
|----------------|--------------|---------------------|
| field_name | Excel_Column | Direct / NULL if "無資料" / Calculate |

#### 2.2 Handle Special Values

**Pattern for "無資料" (No Data)**:
```python
# For fields that should be NULL
if value is not None:
    if str(value).strip() == '無資料':
        update_parts.append(f"field_name = NULL")
    else:
        update_parts.append(f"field_name = {value}")

# For fields that should be 0
if value is not None:
    if str(value).strip() == '無資料':
        update_parts.append(f"field_name = 0")
    else:
        update_parts.append(f"field_name = {value}")
```

#### 2.3 SQL String Escaping

Always escape single quotes in SQL strings:

```python
def escape_sql_string(value):
    if value is None or value == '':
        return 'NULL'
    if isinstance(value, str):
        escaped = value.replace("'", "''")  # Escape single quotes
        return f"'{escaped}'"
    return str(value)
```

#### 2.4 Dynamic Field Building

Only include fields that have values:

```python
update_parts = []

if school_no is not None:
    update_parts.append(f"school_no = {school_no}")
if city is not None:
    update_parts.append(f"city = {escape_sql_string(city)}")

# Build final SQL
if update_parts:
    sql = f"UPDATE table_name SET {', '.join(update_parts)} WHERE condition;"
```

### Phase 3: INSERT SQL with Cross-Sheet Lookup

#### 3.1 Build Lookup Dictionary

For cross-year or cross-table mappings:

```python
# Read lookup sheet
lookup_dict = {}
ws_lookup = wb['Lookup_Sheet_Name']

for row in ws_lookup.iter_rows(min_row=2, values_only=True):
    key = row[key_column_index]
    value = row[value_column_index]
    
    if key:
        lookup_dict[key] = value

print(f"Built lookup table with {len(lookup_dict)} mappings")
```

#### 3.2 Handle "NEW" Values in Lookups

**Critical**: Check for "NEW" at multiple points:

```python
# When setting last_year value
if str(value).strip().upper() == 'NEW':
    last_year = 'NULL'
else:
    last_year = value

# When looking up values
if key in lookup_dict:
    result = lookup_dict[key]
    # Check if result is also "NEW"
    if result and str(result).strip().upper() != 'NEW':
        two_years_ago = result
    else:
        two_years_ago = 'NULL'
```

#### 3.3 INSERT Statement Pattern

```python
sql = f"""INSERT INTO table_name 
(field1, field2, field3, field4)
VALUES ({value1}, {value2}, {value3}, {value4});"""
```

### Phase 4: Data Quality Validation

#### 4.1 URL Validation Tool

Create a parallel URL checker:

```python
from concurrent.futures import ThreadPoolExecutor
import requests

def check_url(url, timeout=10):
    try:
        response = requests.get(url, timeout=timeout, allow_redirects=True)
        return (url, 'OK' if response.status_code == 200 else f'HTTP {response.status_code}')
    except requests.exceptions.Timeout:
        return (url, 'TIMEOUT')
    except requests.exceptions.ConnectionError:
        return (url, 'CONNECTION_ERROR')
    except Exception as e:
        return (url, f'ERROR: {str(e)}')

# Parallel checking
with ThreadPoolExecutor(max_workers=10) as executor:
    futures = {executor.submit(check_url, url): url for url in urls}
    for future in as_completed(futures):
        url, status = future.result()
        # Process result
```

## Common Pitfalls and Solutions

### Pitfall 1: Excel Formula Objects

**Problem**: Reading formula objects instead of calculated values

**Solution**: Always use `data_only=True`
```python
wb = load_workbook(excel_file, data_only=True)
```

### Pitfall 2: Active Sheet Assumption

**Problem**: Excel file has multiple sheets, reading wrong one

**Solution**: Explicitly specify sheet name
```python
# Bad
ws = wb.active

# Good
ws = wb['Specific_Sheet_Name']
```

### Pitfall 3: Incomplete "NEW" Handling

**Problem**: "NEW" values appearing in SQL output

**Solution**: Check at all transformation points
```python
# Check when reading
if str(value).strip().upper() == 'NEW':
    value = None

# Check after lookup
if result and str(result).strip().upper() != 'NEW':
    use_result = result
```

### Pitfall 4: String Encoding Issues

**Problem**: Chinese characters not displaying correctly

**Solution**: Use UTF-8 everywhere
```python
with open(file, 'w', encoding='utf-8') as f:
    f.write(content)
```

### Pitfall 5: Traditional vs Simplified Chinese

**Problem**: 台北市 vs 臺北市 not matched

**Solution**: Include both variants in mapping
```python
region_map = {
    '台北市': 1,
    '臺北市': 1,  # Traditional form
    '台中市': 3,
    '臺中市': 3,  # Traditional form
}
```

## Validation Checklist

After generating SQL, validate:

```bash
# Count statements
grep -c "UPDATE\|INSERT INTO" output.sql

# Check for "NEW" strings (should be 0)
grep -c "NEW" output.sql

# Check for specific patterns
grep "field_name = NULL" output.sql | wc -l

# Verify sample records
head -20 output.sql
tail -20 output.sql
```

## Best Practices

### 1. Incremental Development

- Start with basic SQL generation
- Add special value handling iteratively
- Test with sample data first
- Validate each transformation

### 2. Error Handling

```python
try:
    # Process row
    pass
except Exception as e:
    print(f"Error processing row {row_num}: {e}")
    continue  # Skip problematic rows
```

### 3. Progress Indicators

For long-running processes:

```python
processed = 0
total = len(data)

for item in data:
    # Process
    processed += 1
    if processed % 50 == 0:
        print(f"Progress: {processed}/{total}")
```

### 4. Report Generation

Always generate a summary report:

```python
print(f"\n{'='*50}")
print(f"Generated {count} SQL statements")
print(f"Output: {output_file}")
print(f"NULL values: {null_count}")
print(f"{'='*50}")
```

## Example Implementation Structure

```python
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from openpyxl import load_workbook

def escape_sql_string(value):
    """Escape SQL strings"""
    # Implementation

def get_mapping(value):
    """Map values (e.g., region codes)"""
    # Implementation

def main():
    # 1. Load Excel
    wb = load_workbook(excel_file, data_only=True)
    ws = wb['Sheet_Name']
    
    # 2. Get headers
    headers = [cell.value for cell in ws[1]]
    col_index = {h: i for i, h in enumerate(headers)}
    
    # 3. Process rows
    sql_statements = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        # Extract and transform data
        # Build SQL statement
        sql_statements.append(sql)
    
    # 4. Write output
    with open(output_file, 'w', encoding='utf-8') as f:
        for sql in sql_statements:
            f.write(sql + '\n\n')
    
    # 5. Print summary
    print(f"Generated {len(sql_statements)} statements")

if __name__ == '__main__':
    main()
```

## Testing Strategy

1. **Unit Test**: Test individual functions with sample data
2. **Integration Test**: Run on small dataset (10-50 rows)
3. **Validation**: Check SQL syntax and data correctness
4. **Full Run**: Process complete dataset
5. **Database Test**: Execute on test database before production

## Tools to Create

Based on this skill, create these tools:

1. **Debug Tool** (`debug_excel.py`) - Inspect Excel structure
2. **UPDATE Generator** - Generate UPDATE SQL
3. **INSERT Generator** - Generate INSERT SQL with lookups
4. **URL Checker** - Validate URLs (if applicable)
5. **Validator** - Check generated SQL

## Success Criteria

✅ All rows from Excel processed  
✅ No "NEW" or "無資料" strings in SQL (properly converted to NULL)  
✅ SQL syntax valid  
✅ Special characters properly escaped  
✅ Cross-sheet lookups working correctly  
✅ Validation tests pass  
✅ Documentation complete  

## References

- openpyxl documentation: https://openpyxl.readthedocs.io/
- SQL best practices for bulk operations
- Python concurrent.futures for parallel processing

---

**Remember**: Always backup the database before executing generated SQL statements in production!
