# SQL 查詢耗時與效能記錄器

- **檔案路徑**：`store/database/sql_query_timer.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：99 行 · 4324 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量跑 SQL 測試腳本並記錄每條查詢嘅執行秒數。

> **程式碼內註解（Docstring）**：
> SQL 查詢耗時與效能記錄器 (covers py2_db_02)
> 
> Input : --db the SQLite file, and --sql-file (repeatable) or --folder of .sql files.
>         A .sql file may hold several queries separated by ";". Put
>         "-- name: Monthly sales" on the line before a query to name it.
>         The database is opened READ-ONLY unless you add --write, so timing a
>         query can never change your data. --repeat N runs each query N times.
> Output: CSV log (--log, default sql_timing_log.csv, appended each run):
>           run time, file, query name, rows returned, min / avg / max seconds,
>           the query plan (EXPLAIN QUERY PLAN) and any error.
>         Also printed on screen, slowest first.
> 
> Example
>     python sql_query_timer.py --db ledger.db --sql-file reports.sql --repeat 5
>     python sql_query_timer.py --db ledger.db --folder sql_tests --log timing.csv
> 
> Dependencies: none (sqlite3, time, csv are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--sql-file`，同其他來源揀一樣）
- .sql 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- .sql 檔資料夾

**3. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--sql-file` | `-` | - |
| `--folder` | `-` | - |
| `--repeat` | `3` | - |
| `--write` | `-` | open read-write (needed for INSERT/UPDATE tests) |
| `--log` | `sql_timing_log.csv` | - |

## 程式結構
- 函式 `def split_queries(text)`（第 29 行）
- 函式 `def main()`（第 48 行）

## 執行方式
```powershell
python store/database/sql_query_timer.py --db <值> --sql-file <值>
```
