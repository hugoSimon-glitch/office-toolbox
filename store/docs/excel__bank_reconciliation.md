# 銀行存款餘額調節表 (Bank Rec Template)

- **檔案路徑**：`store/excel/bank_reconciliation.py`
- **分類**：📊 Excel / 對數
- **規模**：169 行 · 7747 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動匯總未兌現支票與在途存款，輸出標準調節表。

> **程式碼內註解（Docstring）**：
> Bank reconciliation statement (covers py_acc_09).
> 
> Matches the cash book (ledger) against the bank statement and builds the
> standard reconciliation:
> 
>     Balance per bank statement
>     + Deposits in transit        (in the cash book, not yet on the statement)
>     - Outstanding (unpresented) cheques / payments
>     = Adjusted bank balance
>     Balance per cash book
>     + / - items on the statement not yet in the cash book (bank charges,
>           interest, direct credits) -> adjust the books
>     = Adjusted book balance        -> must equal the adjusted bank balance
> 
> Matching (in this order, each line used once):
>     1. same cheque / reference number and same amount
>     2. same amount and dates within --days (default 5)
> Input : two Excel/CSV files, each with Date, Description, Amount
>         (+ receipts / - payments, as seen from the company), optional Ref.
>         Or use Deposit / Withdrawal columns: --in-col Deposit --out-col Withdrawal
> Output: Excel "Reconciliation", "Book only", "Bank only", "Matched".
> 
> Example
>     python bank_reconciliation.py --book cashbook_dec.xlsx --bank stmt_dec.xlsx         --bank-balance 11300.73 --book-balance 13850.00 --as-at 2026-12-31
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--book`，必須）
- 收款正數、付款負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Description | 必填 | `--desc-col` |
| Amount | 必填 | `--amt-col` |
| Ref | 可選 | `--ref-col` |

**2. 第一張工作表（名稱任意）**（參數 `--bank`，必須）
- 用收入／支出兩欄就填 --in-col、--out-col，唔使 Amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Description | 必填 | `--desc-col` |
| Amount | 必填 | `--amt-col` |
| Ref | 可選 | `--ref-col` |
| （你用 --in-col 填嘅欄名） | 可選 | `--in-col` |
| （你用 --out-col 填嘅欄名） | 可選 | `--out-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `matched.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `rec_df.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--book` | `-` | - |
| `--bank` | `-` | - |
| `--book-balance` | `-` | cash book balance at the date |
| `--bank-balance` | `-` | bank statement closing balance |
| `--as-at` | `-` | - |
| `--date-col` | `Date` | - |
| `--desc-col` | `Description` | - |
| `--amt-col` | `Amount` | - |
| `--ref-col` | `Ref` | - |
| `--in-col` | `-` | - |
| `--out-col` | `-` | - |
| `--days` | `5` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Bank_Reconciliation.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 39 行）
- 函式 `def prepare(df, a, label)`（第 46 行）
- 函式 `def match(book, bank, days)`（第 63 行）
- 函式 `def main()`（第 88 行）

## 執行方式
```powershell
python store/excel/bank_reconciliation.py --book <值> --bank <值>
```
