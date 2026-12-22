# 大型 CSV 分批轉入 SQLite 防爆記憶體

- **檔案路徑**：`store/database/big_csv_to_sqlite.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：80 行 · 3516 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
使用 chunksize 逐批寫入百萬行級 CSV 並建立索引。

> **程式碼內註解（Docstring）**：
> Load a very large CSV (millions of rows) into SQLite in chunks, then index it (covers py_db_08).
> 
> Only --chunksize rows are in memory at a time, so a 5 GB GL dump loads on
> an ordinary laptop. Steps:
>   1. reads the CSV in chunks (pandas chunksize); all columns as text by
>      default so codes keep their leading zeros (--numeric "Amount,Qty"
>      converts the named columns to numbers; commas are removed first)
>   2. appends each chunk to the table inside one transaction, with
>      PRAGMA journal_mode=WAL / synchronous=OFF for speed during the load
>   3. creates indexes on --index columns (e.g. "Account,Date")
>   4. ANALYZE + prints rows / seconds and checks the row count
> --replace drops the table first; otherwise rows are appended.
> Encoding: utf-8-sig by default; use --encoding big5 or cp950 for old HK
> system exports, or gb18030 for mainland ones.
> 
> Example
>     python big_csv_to_sqlite.py --csv gl_2020_2026.csv --db gl.db --table gl --numeric Amount --index "Account,Date" --replace
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--csv`，必須）
- 大型 CSV，第 1 列係標題，欄位不限；欄名會變成資料庫欄名

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--csv` | `-` | - |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--chunksize` | `100000` | - |
| `--numeric` | `-` | columns to store as numbers |
| `--index` | `-` | columns to index, comma separated |
| `--sep` | `,` | - |
| `--encoding` | `utf-8-sig` | - |
| `--replace` | `-` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/database/big_csv_to_sqlite.py --csv <值> --db <值>
```
