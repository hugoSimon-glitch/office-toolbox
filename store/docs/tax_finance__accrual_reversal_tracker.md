# 應計費用 (Accrual) 月底沖銷追蹤

- **檔案路徑**：`store/tax_finance/accrual_reversal_tracker.py`
- **分類**：💰 稅務 / 財務
- **規模**：101 行 · 4655 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
追蹤本月 Accrual 同下月 Reversal 有冇漏沖銷。

> **程式碼內註解（Docstring）**：
> Accrual vs next-month reversal tracker (covers py_acc_03).
> 
> Checks that every accrual booked this month is reversed next month, for
> the same amount, and lists anything left over.
> 
> Input : one Excel/CSV of journal lines (both months) with columns
>           Ref, Type, Date, Amount[, Description]
>         Type = "Accrual" or "Reversal" (any text starting with ACC / REV)
>         Ref  = the accrual reference used on both entries
>         (Reversal amounts may be negative or positive - only size is compared.)
> Output: Excel with
>           "Not reversed"     accruals with no reversal yet (days outstanding)
>           "Amount mismatch"  reversal amount <> accrual amount
>           "Reversal only"    reversals with no matching accrual
>           "All"              full match table
> 
> Example
>     python accrual_reversal_tracker.py --input accruals_nov_dec.xlsx --as-at 2026-12-31
>     python accrual_reversal_tracker.py --input je.csv --type-col "Entry Type" --max-days 30
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- Type 以 ACC / REV 開頭

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Type | 必填 | `--type-col` |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `m.to_excel()` 輸出報表或檔案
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
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--ref-col` | `Ref` | - |
| `--type-col` | `Type` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--as-at` | `-` | - |
| `--max-days` | `30` | flag accruals older than this |
| `--out` | `Accrual_Reversal_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 34 行）
- 函式 `def main()`（第 41 行）

## 執行方式
```powershell
python store/tax_finance/accrual_reversal_tracker.py --input <值> --sheet <值>
```
