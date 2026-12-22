# 資料庫重複主鍵 / 孤兒紀錄檢查

- **檔案路徑**：`store/database/orphan_check.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：96 行 · 4587 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查兩表外鍵關聯是否完整，列出無對應主檔嘅紀錄。

> **程式碼內註解（Docstring）**：
> Referential checks between a master table and a detail table (covers py_db_09).
> 
> Examples of what it catches:
>   * GL lines whose account code is not in the chart of accounts
>   * invoices whose customer is not in the customer master
>   * duplicate primary keys in the master (two vendors with the same code)
>   * master records never used (dormant vendors / accounts) - optional
> Input : two tables in a SQLite DB (--db), or two Excel/CSV files
>         (loaded into an in-memory database).
>           --master  table/file   --master-key  column(s) e.g. "account"
>           --detail  table/file   --detail-key  column(s) e.g. "acct_code"
>         Composite keys: "entity,account" on both sides (same order).
> Output: Excel with "Orphans" (detail rows with no master), "Duplicate keys"
>         (in the master), "Unused master" (--unused) and "Summary".
> Keys are compared as trimmed upper-case text so 1001 and "1001 " match.
> 
> Example
>     python orphan_check.py --db finance.db --master coa --master-key account --detail gl --detail-key account
>     python orphan_check.py --master vendor_master.xlsx --master-key "Vendor Code" --detail ap_invoices.xlsx --detail-key Vendor --unused
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）
- 主檔；用 --db 時就填資料表名

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --master-key 填嘅欄名） | 必填 | `--master-key` |

**2. 第一張工作表（名稱任意）**（參數 `--detail`，必須）
- 明細；用 --db 時就填資料表名

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --detail-key 填嘅欄名） | 必填 | `--detail-key` |

**3. 唔係工作表**（參數 `--db`，可選）
- 改用資料庫時：SQLite 檔

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `dups.to_excel()` 輸出報表或檔案
- `orphans.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `summary.to_excel()` 輸出報表或檔案
- `unused.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | SQLite database (omit when using files) |
| `--master` | `-` | - |
| `--master-key` | `-` | - |
| `--detail` | `-` | - |
| `--detail-key` | `-` | - |
| `--unused` | `-` | - |
| `--out` | `Orphan_Check.xlsx` | - |

## 程式結構
- 函式 `def load(con, src, name)`（第 31 行）
- 函式 `def keyexpr(alias, cols)`（第 40 行）
- 函式 `def main()`（第 44 行）

## 執行方式
```powershell
python store/database/orphan_check.py --db <值> --master <值>
```
