# 115學年度四技甄選簡章資料 SQL 更新工具

本專案提供自動化工具，根據 Excel 檔案生成 UPDATE SQL 語句，用於更新 `stud_tve_enrollment_school_major_info` 資料表。

## 📁 專案檔案

- `generate_update_sql.py` - Python 腳本，讀取 Excel 並生成 UPDATE SQL 語句
- `generate_annual_major_map_sql.py` - **年度科系對應 SQL 生成工具**，生成 INSERT SQL 語句
- `check_website_urls.py` - **URL 檢查工具**，驗證系所官網連結是否有效
- `update_stud_tve_enrollment.sql` - 生成的 UPDATE SQL 語句 (2,659 條)
- `insert_stud_tve_annual_major_map.sql` - 生成的 INSERT SQL 語句 (2,659 條)
- `inputExcel/115統測簡章校系_比對升學就業地圖.xlsx` - 來源資料 Excel 檔案

## 🚀 使用方法

### 1. 安裝相依套件

```bash
pip3 install openpyxl
```

### 2. 執行腳本生成 SQL

```bash
python3 generate_update_sql.py
```

### 3. 生成年度科系對應 INSERT SQL

生成 `stud_tve_annual_major_map` 資料表的 INSERT SQL：

```bash
python3 generate_annual_major_map_sql.py
```

此工具會：
- 讀取 Excel 兩個工作表 (`115對比114年` 和 `114對比113年`)
- 執行跨年度科系代碼對應查找
- 自動處理 "NEW" 值轉換為 NULL
- 生成 INSERT SQL 檔案 `insert_stud_tve_annual_major_map.sql`

> [!NOTE]
> 此工具會自動建立 program_code_114 → program_code_113 的查找對應表。

### 4. 檢查系所官網連結 (可選)

檢查 Excel 中的系所官網連結是否有效：

```bash
python3 check_website_urls.py
```

此工具會：
- 平行檢查所有 URL (預設 10 個並行請求)
- 自動處理各種錯誤 (404、timeout、SSL 錯誤等)
- 生成詳細報告 `broken_urls_report.txt`
- 顯示進度和統計資訊

> [!NOTE]
> URL 檢查可能需要數分鐘，取決於網路速度和 URL 數量。

### 4. 執行 SQL 更新

將生成的 `update_stud_tve_enrollment.sql` 匯入資料庫執行。

> [!CAUTION]
> 執行前請務必備份資料庫！

## 📊 資料欄位對應

| 資料表欄位 | Excel 來源欄位 | 資料轉換規則 |
|-----------|---------------|-------------|
| `school_no` | 104學校代碼 | 直接對應 (**若為 "無資料" 則設為 NULL**) |
| `major_no` | 104科系代碼 | 直接對應 (**若為 "無資料" 則設為 NULL**) |
| `registration` | 註冊率 | 直接對應 (**若為 "無資料" 則設為 0**) |
| `major_official_web_sites` | 系所官網 | 直接對應 |
| `school_type` | 公/私立 | 私立 = 1, 公立 = 2 |
| `city` | 縣市 | 直接對應 |
| `region` | 縣市 (自動對應) | 依縣市自動設定區域代碼 |

## 🗺️ 區域代碼對應表

| 區域代碼 | 區域名稱 | 包含縣市 |
|---------|---------|---------|
| 1 | 北北基 | 台北市、臺北市、新北市、基隆市 |
| 2 | 桃竹苗 | 桃園市、新竹市、新竹縣、苗栗縣 |
| 3 | 中投 | 台中市、臺中市、彰化縣、南投縣 |
| 4 | 雲嘉南 | 雲林縣、嘉義縣、嘉義市、台南市、臺南市 |
| 5 | 高屏金 | 高雄市、屏東縣、**屏東市**、金門縣、**澎湖縣** |
| 6 | 宜花東 | 宜蘭縣、花蓮縣、台東縣、臺東縣、**臺東市** |

> [!NOTE]
> 支援簡體 (台) 和繁體 (臺) 字形，確保所有縣市都能正確對應區域代碼。

## 🔧 資料處理規則

### "無資料" 值處理

當 Excel 中出現 "無資料" 字串時，轉換規則如下：

- **school_no**: → `NULL`
- **major_no**: → `NULL`
- **registration**: → `0`

### WHERE 條件

所有 UPDATE 語句使用固定條件：

```sql
WHERE enrollment_year = 115 AND enrollment_major_no = {簡章科系代碼}
```

## 📈 生成統計

- **總語句數**: 2,659 條 UPDATE 語句
- **school_no = NULL**: 25 條 (Excel 為 "無資料")
- **major_no = NULL**: 77 條 (Excel 為 "無資料")
- **registration = 0**: 47 條 (Excel 為 "無資料")

## 💡 範例

### 範例 SQL 語句

```sql
UPDATE stud_tve_enrollment_school_major_info
SET school_no = 5020000000, 
    major_no = 520201, 
    registration = 100, 
    major_official_web_sites = 'https://www.me.ntust.edu.tw', 
    school_type = 2, 
    city = '臺北市', 
    region = 1
WHERE enrollment_year = 115 AND enrollment_major_no = 101001;
```

### 包含 NULL 值的範例

```sql
UPDATE stud_tve_enrollment_school_major_info
SET school_no = NULL, 
    major_no = NULL, 
    registration = 0, 
    major_official_web_sites = 'https://mdm.ntc.edu.tw/', 
    school_type = 2, 
    city = '臺東市', 
    region = 6
WHERE enrollment_year = 115 AND enrollment_major_no = 115032;
```

## ⚠️ 注意事項

1. **執行前備份**: 執行 SQL 前務必備份資料庫
2. **測試環境**: 建議先在測試環境驗證 SQL 語句
3. **檢查資料**: 執行後檢查更新筆數是否符合預期
4. **字元編碼**: 確保資料庫支援 UTF-8 編碼以正確顯示中文

## 🔧 故障排除

### Excel 檔案無法正確讀取

如果腳本生成 0 條 SQL 語句或欄位錯誤，請確認：

1. **Excel 工作表名稱**: 腳本會從 `115校系基本資料_2659筆` 工作表讀取資料
2. **檔案位置**: Excel 檔案位置為 `inputExcel/115統測簡章校系_比對升學就業地圖.xlsx`
3. **欄位名稱**: 確認工作表中包含所需的欄位（參考上方欄位對應表）

若 Excel 檔案有多個工作表且結構改變，需修改 `generate_update_sql.py` 中的 `sheet_name` 變數。

### 除錯工具

使用 `debug_excel.py` 檢查 Excel 檔案結構：

```bash
python3 debug_excel.py
```

此腳本會顯示所有工作表名稱、欄位數量和欄位名稱。

## 📝 產生日期

最後更新：2026-02-05

## 🔗 相關文件

詳細技術文件請參考：[sql_generation_summary.md](/.gemini/antigravity/brain/d20a001d-9ff0-4d29-ad61-6d25aba4e76d/sql_generation_summary.md)
