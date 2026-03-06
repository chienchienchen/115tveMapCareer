---
name: Development History Documentation Generator
description: Create comprehensive development history documents that record the complete task and planning process of a project
---

# Development History Documentation Generator

This skill guides you through creating detailed development history documents that capture the entire journey of a project, from initial planning to final implementation.

## When to Use This Skill

Use this skill when you need to:
- Document a completed project's development process
- Create a comprehensive record of tasks, plans, and problem-solving
- Preserve knowledge about design decisions and evolution
- Write retrospective documentation for team learning
- Generate project completion reports

## Document Structure

A complete development history document should include:

### 1. Project Overview Section
```markdown
## 專案概述

### 目標
[Clear statement of what the project aims to achieve]

### 資料來源
- **Source files**: [List all input files]
- **Data volume**: [Number of records/items]
- **Key worksheets/tables**: [Important data sources]

### 目標資料表/系統
[What systems or tables are being updated/created]
```

### 2. Phase-by-Phase Documentation

For each major phase, document:

#### Phase Header Template
```markdown
## 階段 [N]：[Phase Name]

### 📝 任務目標
[What needs to be accomplished]

### 🎯 需求分析
[Detailed requirements breakdown]
- Data mappings (use tables)
- Special handling rules
- Business logic

### 📋 實施計劃
[Step-by-step plan with sub-sections]
```

#### Implementation Plan Sub-sections
```markdown
#### 階段 1: [Setup/Research]
1. Environment preparation
2. Analysis tasks
3. Initial exploration

#### 階段 2: [Development]
1. Core implementation
2. Feature additions
3. Integration work

#### 階段 3: [Problem Solving]
[Document each problem with this pattern]

**問題 [N]: [Problem Title]**
- **現象**: [What was observed]
- **原因**: [Root cause]
- **解決**: [Solution implemented]

[Optional: Code snippets showing before/after]
```

### 3. Results and Validation

```markdown
### ✅ 最終成果

- **輸出檔案**: [Output files with links]
- **數量統計**: [Counts, percentages]
- **特殊處理統計**: [Edge cases handled]

**範例語句/輸出**:
[Show actual examples of the output]
```

### 4. Timeline Documentation

```markdown
## 完整時間線

### 第 [N] 天：[Major Work]
| 時間 | 任務 | 成果 |
|-----|------|------|
| 初期 | [Task] | [Result] |
| 中期 | [Task] | [Result] |
| 問題 | [Issues] | [Resolutions] |
| 後期 | [Task] | [Result] |
| 最終 | [Task] | [Result] |
```

### 5. Lessons Learned

```markdown
## 經驗總結

### 🎯 成功關鍵因素
1. **[Factor 1]**
   - Details
   - Why it worked

2. **[Factor 2]**
   - Details
   - Impact

### 📚 技術要點
[Key technical learnings with code examples]

### ⚠️ 常見陷阱
[Common mistakes and how to avoid them]

### 🔧 工具與腳本
[List of tools created, with descriptions]

### 📊 最終統計
[Summary table of all project metrics]
```

## Step-by-Step Process

### Step 1: Gather Information

Before starting, collect:

✅ Original requirements/task descriptions  
✅ Implementation plans (if created)  
✅ Task checklists (task.md)  
✅ Code files and their evolution  
✅ Test results and validation outputs  
✅ Problem-solution records  
✅ Final statistics and metrics  

### Step 2: Structure the Timeline

Create a chronological flow:

```markdown
1. Initial planning → Requirements analysis
2. First implementation → Problems encountered
3. Iterations and fixes → Validation
4. Final testing → Documentation
```

### Step 3: Document Each Problem

Use this consistent pattern for every problem:

```markdown
**問題 [N]: [Descriptive Title]**
- **現象**: [Specific observation - what went wrong]
- **原因**: [Root cause analysis - why it happened]
- **解決**: [Solution - what was changed]

[Optional: Include code diff or example]
```

**Example**:
```markdown
**問題 3: "無資料" 未正確轉換**
- **現象**: SQL 中出現字串 "無資料" 而非 NULL
- **原因**: 未檢查特殊字串值
- **解決**: 加入條件判斷 `if str(value).strip() == '無資料'`
```

### Step 4: Use Visual Aids

Include tables for clarity:

```markdown
| Parameter | Before | After | Reason |
|-----------|--------|-------|--------|
| Timeout | 5s | 10s | Reduce failures |
| Workers | 5 | 10 | Improve speed |
```

Include code examples:
```markdown
**修復前**:
```python
# Problematic code
```

**修復後**:
```python
# Fixed code
```
```

### Step 5: Add Metrics and Statistics

Always include quantifiable results:

```markdown
### 📊 最終統計

| 項目 | 數量 |
|-----|------|
| Python 腳本 | X 個 |
| SQL 語句 | X 條 |
| 處理記錄數 | X 筆 |
| 發現問題數 | X 個 |
| 總開發時間 | X 天/小時 |
```

### Step 6: Write Lessons Learned

Identify patterns:

```markdown
### 成功關鍵
1. **逐步迭代** - 先基本功能，再優化
2. **完整測試** - 每次改動後驗證
3. **問題記錄** - 追蹤所有遇到的問題

### 技術要點
1. **[Technical Learning 1]**
   - What was learned
   - Code example
   - When to apply

### 常見陷阱  
1. **[Pitfall 1]**
   - Why it happens
   - How to avoid
   - Detection method
```

## Best Practices

### 1. Be Specific and Concrete

❌ Bad: "Fixed some bugs"  
✅ Good: "修復問題 3: Excel 工作表選擇錯誤 - 明確指定工作表名稱而非使用 wb.active"

### 2. Show Evolution, Not Just Final State

Document the journey:
- Initial approach
- Problems discovered
- Iterations made
- Final solution

### 3. Use Consistent Formatting

Maintain consistent:
- Section headers (##, ###, ####)
- Problem documentation format
- Table structures
- Code block styles

### 4. Include Examples

For every major point, provide:
- Code snippets
- SQL examples
- Configuration samples
- Output examples

### 5. Link to Actual Files

```markdown
- **輸出檔案**: [output.sql](file:///absolute/path/to/output.sql)
- **腳本**: [script.py](file:///path/to/script.py)
```

### 6. Quantify Everything

Add numbers to make points concrete:
- "2,659 records processed"
- "74.1% success rate"
- "6 minutes execution time"
- "7 problems solved"

## Template Structure

```markdown
# [Project Name] - 完整開發歷程

[Brief introduction paragraph]

---

## 📋 目錄
[Auto-generated or manual TOC]

---

## 專案概述
[As detailed above]

---

## 階段一：[Phase 1 Name]
### 📝 任務目標
### 🎯 需求分析
### 📋 實施計劃
### ✅ 最終成果

---

## 階段二：[Phase 2 Name]
[Same structure as Phase 1]

---

## 階段三：[Phase 3 Name]
[Same structure as Phase 1]

---

## 完整時間線
[Timeline table for all phases]

---

## 經驗總結
### 🎯 成功關鍵因素
### 📚 技術要點
### ⚠️ 常見陷阱
### 🔧 工具與腳本
### 📊 最終統計

---

## 🎉 專案成果
### 達成目標
### 可用性
### 維護性

---

**文檔版本**: 1.0
**最後更新**: [Date]
**作者**: [Author]
**專案週期**: [Start Date] ~ [End Date]
```

## Example Problem Documentation

Here's a complete example of documenting a problem:

```markdown
**問題 4: 區域代碼對應不完整**

- **現象**: 部分學校的 SQL 語句中 region 欄位為空或錯誤
  
- **原因**: 
  - Excel 資料中使用傳統字形（臺北市、臺中市）
  - 原始的 `get_region_code()` 函數只有簡體字對應
  - 導致查找失敗返回 None

- **解決**: 
  擴充 `get_region_code` 函數，加入所有字形變體：
  
  ```python
  region_map = {
      '台北市': 1, '臺北市': 1,  # 新增傳統字形
      '台中市': 3, '臺中市': 3,  # 新增傳統字形
      '台南市': 4, '臺南市': 4,  # 新增傳統字形
      '台東縣': 6, '臺東縣': 6, '臺東市': 6,  # 新增傳統字形與縣市
  }
  ```

- **驗證**: 
  重新生成 SQL 後，所有 2,659 條語句都有正確的 region 值

- **學習**: 
  處理中文資料時，必須考慮簡繁體和不同字形變體
```

## Validation Checklist

Before finalizing your development history document:

✅ All phases documented with consistent structure  
✅ Every problem has: 現象, 原因, 解決  
✅ Code examples are included where relevant  
✅ Timeline is complete and accurate  
✅ Statistics and metrics are provided  
✅ Lessons learned section is comprehensive  
✅ Links to files are correct and working  
✅ Formatting is consistent throughout  
✅ Examples are concrete and specific  
✅ Technical terms explained where necessary  

## Common Mistakes to Avoid

### ❌ Mistake 1: Too Vague
"Fixed the bug" → Doesn't explain what, why, or how

### ✅ Correction
"修復問題 5: school_no '無資料' 處理 - 加入字串檢查將 '無資料' 轉換為 NULL"

### ❌ Mistake 2: Missing Context
Just showing final code without explaining the journey

### ✅ Correction
Show: initial approach → problem → iterations → final solution

### ❌ Mistake 3: No Metrics
"Many files were processed successfully"

### ✅ Correction
"成功處理 2,659 筆記錄，生成率 100%，其中 25 筆 school_no 為 NULL"

### ❌ Mistake 4: Inconsistent Format
Different problem documentation styles

### ✅ Correction
Use the same template for all problems (現象, 原因, 解決)

## Tools to Help

Create helper scripts to generate statistics:

```bash
# Count files
find . -name "*.py" | wc -l

# Count lines of code
cat *.py | wc -l

# Count SQL statements
grep -c "INSERT\|UPDATE" output.sql

# Get file sizes
ls -lh output/*
```

## Final Tips

1. **Write as you go** - Don't wait until the end
2. **Take screenshots** - Visual proof of results
3. **Save error messages** - Exact text helps later
4. **Version control** - Track changes in code
5. **Review and refine** - Edit for clarity after completion

---

**Remember**: A good development history is not just a log—it's a learning resource that helps others (and your future self) understand the complete journey and avoid repeating mistakes.
