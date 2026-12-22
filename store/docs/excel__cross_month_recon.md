# 跨月份歷史交易 SQL 快速對數

- **檔案路徑**：`store/excel/cross_month_recon.py`
- **分類**：📊 Excel / 對數
- **規模**：122 行 · 5545 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 SQL 視窗函數快速搵出跨月未配對或重複入帳紀錄。

> **程式碼內註解（Docstring）**：
> Cross-month transaction checks with SQL window functions (covers py_db_04).
> 
> Finds, across many months of postings:
>   1. DUPLICATES   - the same party + reference + amount posted more than
>                     once (often in two different months)
>   2. NOT CLEARED  - references whose postings do not net to zero, e.g. an
>                     invoice never paid, an accrual never reversed, a
>                     suspense item left open; shows months open and the
>                     running balance by month (LAG / SUM OVER)
>   3. LATE CLEARED - references that net to zero but only after
>                     more than --max-months months
> Input : either a table in a SQLite DB (--db + --table) or an Excel/CSV file
>         (loaded into an in-memory SQLite DB). Columns (rename with options):
>           Date, Party, Ref, Amount   (Amount signed: Dr +, Cr -)
> Output: Excel with sheets Duplicates, Not cleared, Late cleared, Monthly
>         running balance; the SQL used is shown at the top of the script.
> Needs SQLite 3.25+ for window functions (Python 3.8+ ships with it).
> 
> Example
>     python cross_month_recon.py --input suspense_2026.xlsx
>     python cross_month_recon.py --db gl.db --table gl --ref-col invoice_no --party-col customer
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 借方正數、貸方負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Party | 必填 | `--party-col` |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定，欄位同上

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `dup.to_excel()` 輸出報表或檔案
- `late.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `run.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | Excel/CSV file |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--date-col` | `Date` | - |
| `--party-col` | `Party` | - |
| `--ref-col` | `Ref` | - |
| `--amt-col` | `Amount` | - |
| `--max-months` | `2` | - |
| `--out` | `Cross_Month_Recon.xlsx` | - |

## 程式結構
- 函式 `def month_diff(a, b)`（第 60 行）
- 函式 `def main()`（第 66 行）

## 執行方式
```powershell
python store/excel/cross_month_recon.py --input <值> --db <值>
```
