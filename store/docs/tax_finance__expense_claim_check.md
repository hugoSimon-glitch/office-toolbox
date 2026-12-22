# 員工報銷單據合規檢查

- **檔案路徑**：`store/tax_finance/expense_claim_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：144 行 · 6841 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查報銷金額超額、缺發票號、週末入帳或重複日期項目。

> **程式碼內註解（Docstring）**：
> Employee expense claim compliance check (covers py_acc_08).
> 
> Rules checked on every claim line (edit LIMITS / options to your policy):
>   * OVER LIMIT       amount above the per-category limit (LIMITS below or
>                      a --limits file with Category, Limit)
>   * NO RECEIPT NO.   receipt / invoice number blank
>   * WEEKEND          expense date on Saturday or Sunday
>   * HOLIDAY          expense date in a --holidays file (one date per line)
>   * SAME DAY TWICE   same employee + same category + same date more than once
>   * DUP RECEIPT      same receipt number used more than once (any employee)
>   * LATE CLAIM       submitted more than --late-days after the expense date
>                      (needs a Submitted column)
>   * ROUND AMOUNT     whole hundreds without cents (optional, --round)
> Input : claims Excel/CSV with Employee, Date, Category, Amount, Receipt No
>         [, Submitted]
> Output: Excel "Exceptions" (one row per issue) and "Claims" (all lines
>         with an Issues column).
> 
> Example
>     python expense_claim_check.py --input claims_dec.xlsx
>     python expense_claim_check.py --input claims.csv --limits limits.xlsx --holidays hk_holidays.txt --late-days 60
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| Date | 必填 | `--date-col` |
| Category | 必填 | `--cat-col` |
| Amount | 必填 | `--amt-col` |
| Receipt No | 必填 | `--rcpt-col` |
| Submitted | 可選 | `--sub-col` |

**2. 第一張工作表（名稱任意）**（參數 `--limits`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Category | 必填 | `--cat-col` |
| Limit | 必填 | - |

**3. 唔係工作表**（參數 `--holidays`，可選）
- 文字檔，每行一個日期 yyyy-mm-dd

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `exc.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--emp-col` | `Employee` | - |
| `--date-col` | `Date` | - |
| `--cat-col` | `Category` | - |
| `--amt-col` | `Amount` | - |
| `--rcpt-col` | `Receipt No` | - |
| `--sub-col` | `Submitted` | - |
| `--limits` | `-` | Excel/CSV with Category, Limit |
| `--holidays` | `-` | text file, one yyyy-mm-dd per line |
| `--late-days` | `90` | - |
| `--round` | `-` | flag round amounts (e.g. 300.00) |
| `--dayfirst` | `-` | - |
| `--out` | `Expense_Claim_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def main()`（第 45 行）

## 執行方式
```powershell
python store/tax_finance/expense_claim_check.py --input <值> --emp-col <值>
```
