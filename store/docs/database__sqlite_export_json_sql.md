# SQLite 轉存 JSON / SQL Dump 匯出器

- **檔案路徑**：`store/database/sqlite_export_json_sql.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：75 行 · 3719 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵將指定資料表匯出為可移植嘅 `.json` 或 `.sql` 檔。

> **程式碼內註解（Docstring）**：
> SQLite 轉存 JSON / SQL Dump 匯出器 (covers py2_db_04)
> 
> Input : --db the SQLite file (opened read-only), --tables "a,b" (default: all
>         tables), --format json | sql | both.
> Output: in --out-dir (default "<db name>_export"):
>           json: one <table>.json per table, a list of rows ({column: value}),
>                 UTF-8, Chinese kept readable; BLOB values are written as hex
>           sql:  <db name>.sql with CREATE TABLE / INSERT statements for the chosen
>                 tables (and their indexes), which rebuilds them in any SQLite with
>                 sqlite3 new.db < file.sql
>         A summary of rows exported per table is printed.
> 
> Example
>     python sqlite_export_json_sql.py --db ledger.db --format both
>     python sqlite_export_json_sql.py --db ledger.db --tables "invoices,payments" --format json --out-dir share
> 
> Dependencies: none (sqlite3, json are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `write_text()` 輸出報表或檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `json`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--tables` | `-` | - |
| `--format` | `json` | - |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def main()`（第 26 行）

## 執行方式
```powershell
python store/database/sqlite_export_json_sql.py --db <值> --tables <值>
```
