# 兩份 SQLite 資料庫差異比較工具

- **檔案路徑**：`store/database/sqlite_db_compare.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：142 行 · 7394 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對兩個 `.db` 檔案嘅資料表結構與紀錄筆數差異。

> **程式碼內註解（Docstring）**：
> 兩份 SQLite 資料庫差異比較工具 (covers py2_db_01)
> 
> Input : two SQLite files, --a old.db --b new.db (both opened read-only).
>         Optional --key "table=col1,col2" (repeatable) to also compare the rows of
>         that table by its key columns.
> Output: Excel (--out) with
>           "Tables"   each table: in A / in B, row count in A and B, difference
>           "Columns"  columns only in A, only in B, or with a different type
>           "Indexes"  indexes only in one database
>           "Rows <table>" (when --key given) rows only in A, only in B, and rows
>                      whose values changed (with the changed columns listed)
> 
> Example
>     python sqlite_db_compare.py --a ledger_2026_11.db --b ledger_2026_12.db
>     python sqlite_db_compare.py --a old.db --b new.db --key "invoices=invoice_no" --key "lines=invoice_no,line_no"
> 
> Dependencies: sqlite3 (standard library), pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--a`，必須）
- 舊 SQLite 資料庫

**2. 唔係工作表**（參數 `--b`，必須）
- 新 SQLite 資料庫

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--a` | `-` | - |
| `--b` | `-` | - |
| `--key` | `-` | "table=col1,col2" |
| `--out` | `db_compare.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 26 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 54 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 65 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def ro(path)`（第 74 行）
- 函式 `def schema(con)`（第 78 行）
- 函式 `def main()`（第 86 行）

## 執行方式
```powershell
python store/database/sqlite_db_compare.py --a <值> --b <值>
```
