# ERP 匯出檔差異同步 (Upsert)

- **檔案路徑**：`store/database/erp_upsert_sync.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：145 行 · 6806 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊 CSV，自動新增/更新變動紀錄並保留 Audit Log。

> **程式碼內註解（Docstring）**：
> Sync a new ERP export into SQLite: insert new rows, update changed ones, keep an audit log (covers py_db_06).
> 
> Each run compares the new CSV/Excel export with the table in the database,
> matched by a key (one or more columns, e.g. --key "Vendor Code"):
>   * NEW key      -> inserted
>   * changed row  -> updated; every changed field is written to audit_log
>                     (table, key, column, old value, new value, time, file)
>   * same row     -> left alone
>   * key missing from the new file -> reported; with --mark-deleted the row
>                     gets _deleted = 1 (never physically deleted)
> All work is one transaction: if anything fails nothing is changed.
> Use --dry-run to see the counts without writing.
> 
> Example
>     python erp_upsert_sync.py --db master.db --table vendors --key "Vendor Code" --input vendor_export_20261219.csv
>     python erp_upsert_sync.py --db master.db --table customers --key "Entity,Customer No" --input cust.xlsx --mark-deleted
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- ERP 匯出檔；其他欄名要同資料表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 必填 | `--key` |

**2. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫；資料表用 --table 指定

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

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
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--key` | `-` | key column(s), comma separated (header names in the file) |
| `--input` | `-` | - |
| `--mark-deleted` | `-` | - |
| `--dry-run` | `-` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/database/erp_upsert_sync.py --db <值> --table <值>
```
