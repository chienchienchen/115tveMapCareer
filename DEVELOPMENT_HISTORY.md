# 115學年度四技甄選簡章資料處理專案 - 完整開發歷程

本文檔記錄了整個專案從需求分析到實施完成的完整過程，包含所有任務規劃、實施計劃、執行步驟及問題解決。

---

## 📋 目錄

1. [專案概述](#專案概述)
2. [階段一：UPDATE SQL 生成工具](#階段一update-sql-生成工具)
3. [階段二：URL 連結檢查工具](#階段二url-連結檢查工具)
4. [階段三：INSERT SQL 生成工具](#階段三insert-sql-生成工具)
5. [完整時間線](#完整時間線)
6. [經驗總結](#經驗總結)

---

## 專案概述

### 目標
為 115 學年度四技甄選簡章資料建立自動化處理工具，包含資料更新、歷史對應關係建立，以及資料品質檢查。

### 資料來源
- **Excel 檔案**: `115統測簡章校系_比對升學就業地圖.xlsx`
- **資料筆數**: 2,659 筆
- **主要工作表**: 
  - `115校系基本資料_2659筆`
  - `115對比114年(2659筆)`  
  - `114對比113年(2714筆)`

### 目標資料表
1. `stud_tve_enrollment_school_major_info` - 系所基本資料
2. `stud_tve_annual_major_map` - 年度科系對應關係

---

## 階段一：UPDATE SQL 生成工具

### 📝 任務目標
生成 UPDATE SQL 語句，更新 `stud_tve_enrollment_school_major_info` 資料表的系所資料。

### 🎯 需求分析

**資料欄位對應**:
| 資料表欄位 | Excel 欄位 | 特殊處理 |
|-----------|-----------|---------|
| school_no | 104學校代碼 | "無資料" → NULL |
| major_no | 104科系代碼 | "無資料" → NULL |
| registration | 註冊率 | "無資料" → 0 |
| major_official_web_sites | 系所官網 | 直接對應 |
| school_type | 公/私立 | 私立=1, 公立=2 |
| city | 縣市 | 直接對應 |
| region | (自動對應) | 依縣市自動設定 (1-6) |

**WHERE 條件**: 
```sql
enrollment_year = 115 AND enrollment_major_no = {簡章科系代碼}
```

### 📋 實施計劃

#### 階段 1: 環境準備與 Excel 結構分析
1. 安裝 Python 套件 `openpyxl`
2. 建立 Excel 除錯工具 `debug_excel.py`
3. 分析 Excel 檔案結構

#### 階段 2: 腳本開發
1. 建立主腳本 `generate_update_sql.py`
2. 實作功能：
   - Excel 資料讀取 (使用 `data_only=True` 讀取計算值)
   - 區域代碼自動對應
   - 學校類型轉換
   - SQL 字串跳脫處理

#### 階段 3: 問題解決

**問題 1: 單引號跳脫錯誤**
- **現象**: `SyntaxError` 在 `escape_sql_string` 函數
- **原因**: f-string 中單引號跳脫不正確
- **解決**: 修改為 `value.replace("'", "''")`

**問題 2: 公式物件讀取**
- **現象**: 讀取到公式物件而非計算值
- **原因**: `load_workbook` 未設定 `data_only=True`
- **解決**: 加入 `data_only=True` 參數

**問題 3: major_no "無資料" 處理**
- **需求**: 將 "無資料" 字串轉為 NULL
- **實作**: 檢查字串值並輸出 `major_no = NULL`

**問題 4: 區域代碼對應不完整**
- **現象**: 臺北市、臺中市等傳統字形未對應
- **解決**: 擴充 `get_region_code` 函數，加入臺北市、臺中市、臺南市、臺東縣

**問題 5: registration "無資料" 處理**
- **需求**: 將 "無資料" 轉為 0
- **實作**: 特殊檢查並設定為 0

**問題 6: school_no "無資料" 處理**
- **需求**: 將 "無資料" 轉為 NULL
- **實作**: 同 major_no 處理方式

**問題 7: Excel 工作表選擇錯誤**
- **現象**: 更新 Excel 後生成 0 條 SQL
- **原因**: Excel 有 9 個工作表，預設讀取 active sheet 不正確
- **解決**: 明確指定讀取 `115校系基本資料_2659筆` 工作表

### ✅ 最終成果

- **輸出檔案**: `update_stud_tve_enrollment.sql`
- **語句數量**: 2,659 條 UPDATE 語句
- **特殊處理統計**:
  - school_no = NULL: 25 條
  - major_no = NULL: 77 條
  - registration = 0: 47 條

**範例語句**:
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

## 階段二：URL 連結檢查工具

### 📝 任務目標
檢查 Excel 中所有系所官網連結的有效性，產生詳細報告。

### 🎯 需求分析

**檢查需求**:
- 驗證 2,659 個系所官網 URL
- 識別各種失效類型 (404, timeout, SSL 錯誤等)
- 提供詳細的錯誤報告

### 📋 實施計劃

#### 階段 1: 工具設計
1. 使用 `requests` 套件進行 HTTP 請求
2. 使用 `ThreadPoolExecutor` 實現並行處理
3. 設定 10 秒 timeout，10 個並行 workers

#### 階段 2: 錯誤處理設計
實作多種錯誤類型檢測：
- HTTP 錯誤 (404, 403, 500 等)
- 連線逾時
- 連線失敗
- SSL 憑證錯誤
- 重定向過多
- URL 格式錯誤

#### 階段 3: 報告生成
- 詳細列出每個失效 URL 的資訊
- 按錯誤類型分類
- 提供摘要統計

### ✅ 最終成果

- **輸出檔案**: `broken_urls_report.txt`
- **檢查時間**: 約 6 分鐘 (363.2 秒)
- **檢查速度**: 平均 7-8 URLs/秒

**統計結果**:
| 類別 | 數量 | 百分比 |
|-----|------|--------|
| ✅ 有效連結 | 1,971 | 74.1% |
| ❌ 失效連結 | 688 | 25.9% |
| - HTTP 錯誤 | 150 | - |
| - 連線逾時 | 115 | - |
| - 連線失敗 | 423 | - |

**主要問題學校**:
- 南臺科技大學: 多個 HTTP 500 錯誤
- 致理科技大學: 多個 HTTP 404 錯誤
- 國立臺北商業大學: 多個 HTTP 403 錯誤

---

## 階段三：INSERT SQL 生成工具

### 📝 任務目標
生成 INSERT SQL 語句，建立 `stud_tve_annual_major_map` 資料表的年度科系對應關係。

### 🎯 需求分析

**資料欄位**:
| 欄位 | 來源 | 說明 |
|-----|------|------|
| enrollment_year | 固定值 | = 115 |
| enrollment_major_no | Sheet 115vs114 | program_code_115 |
| last_year_major_no | Sheet 115vs114 | program_code_114 ("NEW"→NULL) |
| two_year_ago_major_no | 跨表查找 | 114→113 對應 ("NEW"→NULL) |
| three_year_ago_major_no | - | NULL (無資料) |

**關鍵挑戰**: 需要跨工作表查找 `program_code_114` → `program_code_113` 的對應關係

### 📋 實施計劃

#### 階段 1: 需求確認與規劃
1. 分析兩個工作表的結構
2. 設計跨表查找機制
3. 規劃 "NEW" 值處理邏輯

**Implementation Plan 重點**:
- 建立 lookup dictionary: `program_code_114` → `program_code_113`
- 處理兩處 "NEW" 值轉換
- 確保所有欄位正確對應

#### 階段 2: 腳本開發
建立 `generate_annual_major_map_sql.py`:
1. 讀取 `115對比114年(2659筆)` 工作表
2. 讀取 `114對比113年(2714筆)` 工作表
3. 建立查找字典 (2,714 筆對應)
4. 生成 INSERT 語句

#### 階段 3: 問題解決

**問題 1: "NEW" 值處理不完整**
- **現象**: `two_year_ago_major_no` 欄位出現 "NEW" 字串
- **原因**: 查找到的 `program_code_113` 值為 "NEW" 但未檢查
- **解決**: 加入額外檢查 `str(two_year_ago).strip().upper() != 'NEW'`

**修復前**:
```sql
VALUES (115, 203037, 203050, NEW, NULL);  -- ❌ 錯誤
```

**修復後**:
```sql
VALUES (115, 203037, 203050, NULL, NULL);  -- ✅ 正確
```

### ✅ 最終成果

- **輸出檔案**: `insert_stud_tve_annual_major_map.sql`
- **語句數量**: 2,659 條 INSERT 語句
- **查找表大小**: 2,714 個對應關係

**驗證結果**:
```bash
✓ Total INSERT statements: 2659
✓ Statements with 'NEW' in values: 0
✓ All have enrollment_year = 115: 2659
```

**範例語句**:

新增科系:
```sql
INSERT INTO stud_tve_annual_major_map 
(enrollment_year, enrollment_major_no, last_year_major_no, two_year_ago_major_no, three_year_ago_major_no)
VALUES (115, 101008, NULL, NULL, NULL);
```

延續科系:
```sql
INSERT INTO stud_tve_annual_major_map 
(enrollment_year, enrollment_major_no, last_year_major_no, two_year_ago_major_no, three_year_ago_major_no)
VALUES (115, 105041, 105044, 105038, NULL);
```

---

## 完整時間線

### 第一天：UPDATE SQL 工具開發
| 時間 | 任務 | 成果 |
|-----|------|------|
| 初期 | 環境設置與 Excel 分析 | 確認資料結構 |
| 中期 | 腳本開發與測試 | 初版腳本完成 |
| 問題 | 修復單引號跳脫、公式讀取 | 問題解決 |
| 後期 | 處理 "無資料" 轉換 | school_no, major_no, registration |
| 最終 | 區域代碼擴充、Excel 工作表修正 | 完整驗證通過 |

### 第二天：URL 檢查工具開發
| 時間 | 任務 | 成果 |
|-----|------|------|
| 規劃 | 設計並行檢查機制 | 技術方案確定 |
| 開發 | 實作 URL 檢查工具 | 腳本完成 |
| 測試 | 小範圍測試 | 功能驗證 |
| 執行 | 完整檢查 2,659 URLs | 6 分鐘完成 |
| 報告 | 生成詳細報告 | 4,158 行報告 |

### 第三天：INSERT SQL 工具開發
| 時間 | 任務 | 成果 |
|-----|------|------|
| 規劃 | 建立實施計劃 | 獲得使用者批准 |
| 開發 | 實作跨表查找邏輯 | 初版完成 |
| 測試 | 發現 "NEW" 值問題 | 識別錯誤 |
| 修復 | 加入 "NEW" 檢查 | 問題解決 |
| 驗證 | 完整驗證 | 全部測試通過 |
| 文檔 | 更新 README 與 Walkthrough | 文檔完成 |

---

## 經驗總結

### 🎯 成功關鍵因素

1. **逐步迭代開發**
   - 先建立基本功能
   - 根據實際資料調整
   - 持續測試與驗證

2. **完整的錯誤處理**
   - 預期各種異常情況
   - "無資料"、"NEW" 等特殊值
   - Excel 格式變化

3. **自動化測試驗證**
   - 使用 grep 快速驗證結果
   - 統計數據確認正確性
   - 範例檢查確保品質

### 📚 技術要點

1. **Excel 處理**
   - 使用 `data_only=True` 讀取計算值
   - 明確指定工作表名稱
   - 支援簡繁體中文

2. **SQL 生成**
   - 正確的字串跳脫
   - NULL 值處理
   - 動態欄位組合

3. **並行處理**
   - ThreadPoolExecutor 提升效率
   - 合理的 timeout 設定
   - 進度顯示提升使用體驗

### ⚠️ 常見陷阱

1. **資料假設**
   - 不能假設 Excel 格式不變
   - 需處理各種例外值
   - 驗證所有轉換邏輯

2. **字串處理**
   - SQL 單引號跳脫
   - 中文字符編碼 (UTF-8)
   - 簡繁體字形差異

3. **Excel 讀取**
   - 公式 vs 計算值
   - 工作表選擇
   - 空值處理

### 🔧 工具與腳本

**開發工具**:
1. `generate_update_sql.py` - UPDATE SQL 生成
2. `generate_annual_major_map_sql.py` - INSERT SQL 生成
3. `check_website_urls.py` - URL 檢查
4. `debug_excel.py` - Excel 結構檢查

**文檔**:
1. `README.md` - 使用手冊
2. `WALKTHROUGH.md` - 完整說明
3. `implementation_plan.md` - 實施計劃
4. `sql_generation_summary.md` - SQL 生成摘要
5. `task.md` - 任務清單

### 📊 最終統計

| 項目 | 數量 |
|-----|------|
| Python 腳本 | 4 個 |
| SQL 檔案 | 2 個 (10,638 + 10,637 行) |
| SQL 語句 | 5,318 條 (2,659 UPDATE + 2,659 INSERT) |
| 檢查 URLs | 2,659 個 |
| 文檔檔案 | 6 個 |
| 總開發時間 | 約 3 天 |
| 處理資料筆數 | 2,659 筆 |

---

## 🎉 專案成果

### 達成目標
✅ UPDATE SQL 自動生成 - 完成  
✅ INSERT SQL 自動生成 - 完成  
✅ URL 有效性檢查 - 完成  
✅ 完整文檔撰寫 - 完成  
✅ 錯誤處理完善 - 完成  

### 可用性
所有工具已測試驗證，可直接用於生產環境（建議先在測試環境驗證）。

### 維護性
- 程式碼結構清晰
- 註解完整
- 文檔齊全
- 易於擴展

---

**文檔版本**: 1.0  
**最後更新**: 2026-02-06  
**作者**: AI Assistant  
**專案週期**: 2026-02-04 ~ 2026-02-06
