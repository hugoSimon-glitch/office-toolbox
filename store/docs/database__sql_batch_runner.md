# SQL 語句批次執行器（讀 `.sql` 檔）

- **檔案路徑**：`store/database/sql_batch_runner.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：96 行 · 4039 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
順序執行資料夾內所有 `.sql` 腳本並匯出執行紀錄。

> **程式碼內註解（Docstring）**：
> SQL 語句批次執行器 讀 .sql 檔 (covers py2_db_09)
> 
> Input : --db SQLite file and --folder of .sql scripts. Files run in name order
>         (use 01_create.sql, 02_load.sql, ... to set the order).
>         Each file runs inside its own transaction: if a statement fails, that
>         whole file is rolled back. By default the run stops at the first failed
>         file; --continue goes on with the next files.
>         --dry-run only lists what would run. --backup copies the database to
>         <db>_before_<time>.db first (recommended).
> Output: run log CSV (--log, default sql_batch_log.csv, appended): time, file,
>         statements, rows changed, seconds, OK / FAILED / ROLLED BACK, error.
> 
> Example
>     python sql_batch_runner.py --db ledger.db --folder month_end_sql --backup
>     python sql_batch_runner.py --db test.db --folder sql --continue --dry-run
> 
> Dependencies: none (sqlite3 is in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- .sql 檔資料夾

**2. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--folder` | `-` | - |
| `--continue` | `-` | - |
| `--dry-run` | `-` | - |
| `--backup` | `-` | - |
| `--log` | `sql_batch_log.csv` | - |

## 程式結構
- 函式 `def statements(text)`（第 28 行）
- 函式 `def main()`（第 41 行）

## 執行方式
```powershell
python store/database/sql_batch_runner.py --db <值> --folder <值>
```
