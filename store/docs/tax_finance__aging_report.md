# 應收 / 應付帳齡分析（AR / AP，可自訂欄位）

- **檔案路徑**：`store/tax_finance/aging_report.py`
- **分類**：💰 稅務 / 財務
- **規模**：127 行 · 5297 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取未收發票 Excel，按截止日期自動分組到 0-30、31-60、61-90、90+ 日區間，並按客戶匯總列出逾期金額。

> **程式碼內註解（Docstring）**：
> AR / AP aging report 0-30 / 31-60 / 61-90 / 90+ (covers idea_ar_aging, py_acc_02).
> 
> Input : Excel/CSV of open (unpaid) invoices with at least
>         party, invoice number, invoice date (or due date) and open amount.
> Output: Excel with sheets
>         "Summary"  - one row per customer / vendor, amount per bucket, total
>         "Detail"   - every invoice with days and bucket
>         "Over90"   - invoices older than 90 days
> 
> Example
>     python aging_report.py --type AR --input open_ar.xlsx --as-at 2026-12-31
>     python aging_report.py --type AP --input open_ap.csv --age-from due --date-col "Due Date"
> 
> Assumptions (change with options)
>     --party-col  Party       customer (AR) or vendor (AP) name
>     --inv-col    Invoice     invoice number
>     --date-col   Date        date used for ageing
>     --amt-col    Amount      open amount (credit notes negative)
>     --age-from   invoice     "invoice" = days since the date;
>                              "due" = days past the due date (not-yet-due -> "Current")
>     Buckets: 0-30, 31-60, 61-90, 90+ (edit BUCKETS below).
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Party | 必填 | `--party-col` |
| Invoice | 必填 | `--inv-col` |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `detail.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--type` | `AR` | - |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--as-at` | `-` | yyyy-mm-dd (default today) |
| `--party-col` | `Party` | - |
| `--inv-col` | `Invoice` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--age-from` | `invoice` | - |
| `--dayfirst` | `-` | text dates are DD/MM/YYYY |
| `--out` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def bucket(days, age_from)`（第 45 行）
- 函式 `def format_book(path)`（第 57 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/tax_finance/aging_report.py --type <值> --input <值>
```
