# 簡易記帳 SQLite CLI / CSV 雙向同步

- **檔案路徑**：`store/tax_finance/ledger_cli.py`
- **分類**：💰 稅務 / 財務
- **規模**：180 行 · 7972 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
維護個人/小公司收支資料庫，支援隨時匯出月結 CSV。

> **程式碼內註解（Docstring）**：
> Simple income / expense ledger in SQLite with CSV import / export (covers py_db_10).
> 
> For personal or small-company bookkeeping from the command line.
> Commands
>     add       --date 2026-12-05 --type expense --category Rent --amount 15000 --desc "Dec rent" [--account Bank]
>     list      [--month 2026-12] [--category Rent]
>     delete    --id 12                      (asks for confirmation; use --yes to skip)
>     summary   [--month 2026-12 | --year 2026]   income / expense by category, net
>     export    --month 2026-12 --out ledger_2026_12.csv   (UTF-8 BOM, opens in Excel)
>     import    --csv bank_or_old_ledger.csv  (columns: date,type,category,amount,description[,account])
>               duplicates (same date, type, category, amount, description) are skipped
> Data is in ledger.db (or --db). Amounts are stored in cents (integers) so
> totals never have floating-point rounding errors.
> 
> Examples
>     python ledger_cli.py add --date 2026-12-01 --type income --category Fees --amount 38000 --desc "Client A"
>     python ledger_cli.py summary --year 2026
>     python ledger_cli.py export --month 2026-12 --out 2026_12.csv
> 
> Dependencies: sqlite3, csv (standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--csv`，必須）
- 只有 import 先需要，只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| date | 必填 | - |
| amount | 必填 | - |
| type | 可選 | - |
| category | 可選 | - |
| description | 可選 | - |
| account | 可選 | - |

**2. 唔係工作表**（參數 `--db`，可選）
- SQLite 帳簿，第一次用會自動建立

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `decimal`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `ledger.db` | - |
| `--date` | `-` | - |
| `--type` | `-` | - |
| `--category` | `-` | - |
| `--amount` | `-` | - |
| `--desc` | `-` | - |
| `--account` | `-` | - |
| `--month` | `-` | - |
| `--category` | `-` | - |
| `--id` | `-` | - |
| `--yes` | `-` | - |
| `--month` | `-` | - |
| `--year` | `-` | - |
| `--month` | `-` | - |
| `--year` | `-` | - |
| `--out` | `-` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def cents(x)`（第 45 行）
- 函式 `def money(c)`（第 49 行）
- 函式 `def check_date(s)`（第 53 行）
- 函式 `def period_filter(a)`（第 62 行）
- 函式 `def main()`（第 70 行）

## 自動檢查注意點
- ⚠️ 使用咗 `input()` 等待鍵盤輸入，喺網頁執行時可能會逾時，建議改用 `argparse` 參數。

## 執行方式
```powershell
python store/tax_finance/ledger_cli.py --db <值> --date <值>
```
