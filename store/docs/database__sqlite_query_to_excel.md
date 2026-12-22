# SQLite 查詢結果一鍵匯出多表 Excel

- **檔案路徑**：`store/database/sqlite_query_to_excel.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：123 行 · 5323 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
執行指定 SQL 查詢並輸出格式化 Excel 報表。

> **程式碼內註解（Docstring）**：
> Run SQL queries on a SQLite database and export each result to its own Excel sheet (covers py_db_02).
> 
> Queries come from --sql "SELECT ..." (repeatable) or --sql-file report.sql.
> In a .sql file separate queries with ";" and name the sheet with a comment
> line just above each query:
>         -- sheet: AR by customer
>         SELECT customer, SUM(amount) AS total FROM ar GROUP BY customer;
>         -- sheet: Big items
>         SELECT * FROM gl WHERE ABS(amount) > 100000;
> Parameters: write :as_at in the SQL and pass --param as_at=2026-12-31.
> Output: one .xlsx; each sheet has a bold frozen header, auto widths,
>         number format #,##0.00 for decimals, a filter, and a TOTAL row for
>         numeric columns (--no-totals to skip). A "Queries" sheet keeps the
>         SQL used, row counts and run time (audit trail).
> Only SELECT / WITH statements are run (the database is opened read-only).
> 
> Example
>     python sqlite_query_to_excel.py --db finance.db --sql-file month_end.sql --out MonthEnd.xlsx
>     python sqlite_query_to_excel.py --db gl.db --sql "SELECT account, SUM(amount) FROM gl GROUP BY 1"
> 
> Dependencies: sqlite3, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

**2. 唔係工作表**（參數 `--sql-file`，同其他來源揀一樣）
- .sql 檔；或者用 --sql

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--sql` | `-` | - |
| `--sql-file` | `-` | - |
| `--param` | `-` | name=value for :name in SQL |
| `--no-totals` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def parse_sql_file(text)`（第 37 行）
- 函式 `def main()`（第 57 行）

## 執行方式
```powershell
python store/database/sqlite_query_to_excel.py --db <值> --sql <值>
```
