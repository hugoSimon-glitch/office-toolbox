# 多份 Excel 批量匯入 SQLite 資料庫

- **檔案路徑**：`store/database/excel_to_sqlite.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：105 行 · 4237 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 `data_in` 所有 Excel/CSV 建立資料表存入本地 `.db`。

> **程式碼內註解（Docstring）**：
> Load every Excel / CSV file in a folder into a local SQLite database (covers py_db_01).
> 
> Each sheet becomes one table:
>     table name = <file name>[_<sheet name>]  (lower case, non-letters -> _)
>     or all files into ONE table with --table NAME (columns lined up by name)
> Columns names are cleaned the same way; a column _source_file (and
> _source_sheet) is added so every row can be traced back.
> --if-exists replace (default) | append | fail
> CSV files are read in chunks, so big CSVs do not run out of memory.
> A table _load_log records file, sheet, table, rows and time of each load.
> 
> Example
>     python excel_to_sqlite.py --folder data_in --db finance.db
>     python excel_to_sqlite.py --folder monthly_gl --db gl.db --table gl --if-exists append
> 
> Then query with:  sqlite3 finance.db   or   sqlite_query_to_excel.py
> 
> Dependencies: sqlite3 (standard library), pandas (openpyxl for .xlsx)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Excel / CSV 資料夾；每張工作表會變成一個資料表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `data_in` | - |
| `--db` | `data.db` | - |
| `--table` | `-` | load everything into this one table |
| `--if-exists` | `replace` | - |
| `--chunksize` | `50000` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def unique_cols(cols)`（第 37 行）
- 函式 `def write(con, df, table, if_exists, src_file, src_sheet)`（第 47 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/database/excel_to_sqlite.py --folder <值> --db <值>
```
