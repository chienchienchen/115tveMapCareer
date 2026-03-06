# 115學年度四技甄選簡章資料處理專案 - 完整說明

本專案提供完整的自動化工具，用於處理 115 學年度四技甄選簡章資料，包含三個主要功能：

1. **UPDATE SQL 生成** - 更新系所基本資料
2. **INSERT SQL 生成** - 年度科系對應資料
3. **URL 連結檢查** - 驗證系所官網有效性

---

## 📁 專案檔案概覽

| 檔案 | 說明 | 輸出檔案 |
|------|------|---------|
| `generate_update_sql.py` | 生成 UPDATE SQL 更新系所資料 | `update_stud_tve_enrollment.sql` |
| `generate_annual_major_map_sql.py` | 生成 INSERT SQL 年度科系對應 | `insert_stud_tve_annual_major_map.sql` |
| `check_website_urls.py` | 檢查系所官網連結有效性 | `broken_urls_report.txt` |
| `debug_excel.py` | 除錯工具，檢查 Excel 結構 | (終端輸出) |

---

## 🛠️ 功能一：UPDATE SQL 生成工具

### 用途
更新 `stud_tve_enrollment_school_major_info` 資料表的系所資料。

### 執行方式
```bash
python3 generate_update_sql.py
```

### 資料來源
- **Excel 檔案**: `inputExcel/115統測簡章校系_比對升學就業地圖.xlsx`
- **工作表**: `115校系基本資料_2659筆`

### 欄位對應

| 資料表欄位 | Excel 欄位 | 轉換規則 |
|-----------|-----------|---------|
| `school_no` | 104學校代碼 | "無資料" → NULL |
| `major_no` | 104科系代碼 | "無資料" → NULL |
| `registration` | 註冊率 | "無資料" → 0 |
| `major_official_web_sites` | 系所官網 | 直接對應 |
| `school_type` | 公/私立 | 私立=1, 公立=2 |
| `city` | 縣市 | 直接對應 |
| `region` | (自動對應) | 依縣市自動設定 |

### 區域代碼對應

| 代碼 | 區域 | 包含縣市 |
|-----|------|---------|
| 1 | 北北基 | 台北市、臺北市、新北市、基隆市 |
| 2 | 桃竹苗 | 桃園市、新竹市、新竹縣、苗栗縣 |
| 3 | 中投 | 台中市、臺中市、彰化縣、南投縣 |
| 4 | 雲嘉南 | 雲林縣、嘉義縣、嘉義市、台南市、臺南市 |
| 5 | 高屏金 | 高雄市、屏東縣、屏東市、金門縣、澎湖縣 |
| 6 | 宜花東 | 宜蘭縣、花蓮縣、台東縣、臺東縣、臺東市 |

### 輸出結果

- **檔案**: `update_stud_tve_enrollment.sql`
- **語句數**: 2,659 條 UPDATE 語句
- **WHERE 條件**: `enrollment_year = 115 AND enrollment_major_no = {簡章科系代碼}`

### 範例 SQL

```sql
UPDATE stud_tve_enrollment_school_major_info
SET school_no = 5020000000, 
    major_no = 520401, 
    registration = 100, 
    major_official_web_sites = 'https://ch.ntust.edu.tw/', 
    school_type = 2, 
    city = '臺北市', 
    region = 1
WHERE enrollment_year = 115 AND enrollment_major_no = 101008;
```

---

## 🔗 功能二：INSERT SQL 生成工具（年度科系對應）

### 用途
生成 `stud_tve_annual_major_map` 資料表的 INSERT SQL，建立跨年度科系代碼對應關係。

### 執行方式
```bash
python3 generate_annual_major_map_sql.py
```

### 資料來源
- **Excel 檔案**: `inputExcel/115統測簡章校系_比對升學就業地圖.xlsx`
- **主要工作表**: `115對比114年(2659筆)`
- **查找工作表**: `114對比113年(2714筆)`

### 欄位對應邏輯

| 資料表欄位 | 資料來源 | 邏輯說明 |
|-----------|---------|---------|
| `enrollment_year` | 固定值 | = 115 |
| `enrollment_major_no` | Sheet 115vs114 | `program_code_115` |
| `last_year_major_no` | Sheet 115vs114 | `program_code_114` ("NEW" → NULL) |
| `two_year_ago_major_no` | 跨表查找 | 從 114→113 對應表查找 ("NEW" → NULL) |
| `three_year_ago_major_no` | - | NULL (無資料) |

### 跨表查找機制

```mermaid
graph LR
    A[115對比114年] -->|program_code_114| B{查找對應表}
    C[114對比113年] -->|建立對應表| B
    B -->|找到| D[program_code_113]
    B -->|未找到或NEW| E[NULL]
```

### 輸出結果

- **檔案**: `insert_stud_tve_annual_major_map.sql`
- **語句數**: 2,659 條 INSERT 語句
- **查找表**: 2,714 個對應關係

### 範例 SQL

**新增科系（無歷史資料）**:
```sql
INSERT INTO stud_tve_annual_major_map 
(enrollment_year, enrollment_major_no, last_year_major_no, two_year_ago_major_no, three_year_ago_major_no)
VALUES (115, 101008, NULL, NULL, NULL);
```

**延續科系（有歷史資料）**:
```sql
INSERT INTO stud_tve_annual_major_map 
(enrollment_year, enrollment_major_no, last_year_major_no, two_year_ago_major_no, three_year_ago_major_no)
VALUES (115, 105041, 105044, 105038, NULL);
```

---

## 🌐 功能三：系所官網連結檢查工具

### 用途
驗證 Excel 中所有系所官網連結的有效性，產生失效連結報告。

### 執行方式
```bash
pip3 install --break-system-packages requests  # 首次使用需安裝
python3 check_website_urls.py
```

### 檢查機制

- **並行處理**: 10 個同時連線
- **逾時設定**: 10 秒
- **錯誤分類**: HTTP錯誤、逾時、連線失敗、SSL錯誤等

### 執行結果統計

| 項目 | 數量 | 百分比 |
|-----|------|--------|
| ✅ 有效連結 | 1,971 | 74.1% |
| ❌ 失效連結 | 688 | 25.9% |
| - HTTP 錯誤 | 150 | - |
| - 連線逾時 | 115 | - |
| - 連線失敗 | 423 | - |

### 輸出檔案

- **報告檔案**: `broken_urls_report.txt`
- **包含內容**:
  - 失效連結詳細資訊（科系代碼、學校、系所、URL、錯誤原因）
  - 按錯誤類型分類
  - 共 4,158 行

### 報告格式範例

```
科系代碼: 102045
學校: 國立雲林科技大學
系所: 應用外語系
URL: https://www.dafl.yuntech.edu.tw/dafl/
錯誤: HTTP 404
```

---

## 🚀 快速開始指南

### 1. 環境準備

```bash
# 安裝 Python 套件
pip3 install --break-system-packages openpyxl requests
```

### 2. 生成所有 SQL 檔案

```bash
# 步驟 1: 生成 UPDATE SQL
python3 generate_update_sql.py

# 步驟 2: 生成 INSERT SQL
python3 generate_annual_major_map_sql.py

# 步驟 3: 檢查系所官網（可選）
python3 check_website_urls.py
```

### 3. 驗證輸出

```bash
# 檢查 UPDATE SQL
grep -c "UPDATE" update_stud_tve_enrollment.sql        # 應該是 2659

# 檢查 INSERT SQL  
grep -c "INSERT INTO" insert_stud_tve_annual_major_map.sql  # 應該是 2659

# 檢查報告
cat broken_urls_report.txt | head -20
```

---

## ⚠️ 重要注意事項

### 執行前

1. **備份資料庫** - 執行 SQL 前務必完整備份
2. **測試環境驗證** - 先在開發環境測試
3. **檢查 Excel 檔案** - 確認檔案路徑和工作表名稱正確

### 資料一致性

1. **主鍵衝突**: INSERT SQL 中 `(enrollment_year, enrollment_major_no)` 為主鍵，確保無重複
2. **外鍵關聯**: 確認 `school_no` 和 `major_no` 在其他資料表中存在
3. **NULL 處理**: "無資料" 會自動轉換為 NULL 或 0（依欄位而定）

### 字元編碼

- 所有檔案使用 **UTF-8** 編碼
- 資料庫需支援 UTF-8 以正確顯示中文
- Excel 檔案應為標準 `.xlsx` 格式

---

## 🔧 故障排除

### Excel 無法讀取

**問題**: 生成 0 條 SQL 語句

**解決方案**:
```bash
# 檢查 Excel 結構
python3 debug_excel.py

# 確認工作表名稱
# - 115校系基本資料_2659筆
# - 115對比114年(2659筆)
# - 114對比113年(2714筆)
```

### 套件未安裝錯誤

**問題**: `ModuleNotFoundError: No module named 'openpyxl'`

**解決方案**:
```bash
pip3 install --break-system-packages openpyxl
pip3 install --break-system-packages requests
```

### "NEW" 值未正確轉換

所有腳本已自動處理 "NEW" 值轉換為 NULL，無需手動處理。

---

## 📊 專案統計摘要

| 項目 | 數值 |
|-----|------|
| UPDATE SQL 語句 | 2,659 條 |
| INSERT SQL 語句 | 2,659 條 |
| 檢查的網址數量 | 2,659 個 |
| 有效網址 | 1,971 個 (74.1%) |
| 失效網址 | 688 個 (25.9%) |
| 區域代碼對應 | 6 個區域 |
| 跨年度對應表 | 2,714 筆 |

---

## 📝 版本資訊

- **最後更新**: 2026-02-06
- **Excel 資料**: 115學年度
- **資料筆數**: 2,659 筆

---

## 🎯 總結

本專案提供三個核心工具，完整處理 115 學年度四技甄選簡章資料：

1. ✅ **系所資料更新** - 自動生成 UPDATE SQL，支援區域代碼自動對應
2. ✅ **年度對應建立** - 跨表查找生成 INSERT SQL，建立歷史對應關係  
3. ✅ **連結有效性驗證** - 並行檢查所有系所官網，產生詳細報告

所有工具皆已測試驗證，可直接使用。建議在正式環境執行前，先在測試環境驗證 SQL 語句的正確性。
