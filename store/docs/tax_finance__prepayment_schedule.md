# 預付費用 (Prepayment) 攤銷時間表

- **檔案路徑**：`store/tax_finance/prepayment_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：131 行 · 5658 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按起止日期自動拆出每月攤銷金額與剩餘餘額表。

> **程式碼內註解（Docstring）**：
> Prepayment amortisation schedule (covers py_acc_04).
> 
> Input : Excel/CSV of prepayments with columns
>           Item, Amount, Start, End
>         (End = last day of the service period, e.g. a 1-year insurance
>          policy 2026-07-01 to 2027-06-30)
> Output: Excel with
>           "Schedule"  - one row per item, one column per month (amortisation),
>                         plus Total and Check (Amount - Total = 0)
>           "Balances"  - remaining prepaid balance at each month end
>           "Journal"   - month-by-month Dr Expense / Cr Prepayment totals
> 
> Methods (--method)
>     monthly : equal amount per month, months counted from the start month
>               to the end month inclusive (common practice) - default
>     daily   : amount spread by days in each month (exact pro-rata)
> The last month takes the rounding difference so each row totals exactly.
> 
> Example
>     python prepayment_schedule.py --input prepay.xlsx
>     python prepayment_schedule.py --input prepay.xlsx --method daily --from 2026-04 --to 2027-03
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- End＝服務期最後一日

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Item | 必填 | `--item-col` |
| Amount | 必填 | `--amt-col` |
| Start | 必填 | `--start-col` |
| End | 必填 | `--end-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `journal.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--item-col` | `Item` | - |
| `--amt-col` | `Amount` | - |
| `--start-col` | `Start` | - |
| `--end-col` | `End` | - |
| `--method` | `monthly` | - |
| `--from` | `-` | first month to show, yyyy-mm |
| `--to` | `-` | last month to show, yyyy-mm |
| `--out` | `Prepayment_Schedule.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 35 行）
- 函式 `def allocate(amount, start, end, method)`（第 42 行）
- 函式 `def main()`（第 58 行）

## 執行方式
```powershell
python store/tax_finance/prepayment_schedule.py --input <值> --sheet <值>
```
