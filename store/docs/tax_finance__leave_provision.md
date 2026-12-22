# 應計薪金與年假撥備計算 (Leave Provision)

- **檔案路徑**：`store/tax_finance/leave_provision.py`
- **分類**：💰 稅務 / 財務
- **規模**：118 行 · 6066 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按員工未放年假日數與日薪自動計算年末年假撥備額。

> **程式碼內註解（Docstring）**：
> 應計薪金與年假撥備計算 Leave Provision (covers py2_acc_03)
> 
> Input : employee file (Excel/CSV) with columns
>           Employee, Unused Days, Monthly Salary
>         Optional column "Daily Rate" overrides the calculated daily rate
>         (use it when you already have the 12-month average daily wage that the
>         Employment Ordinance uses for annual leave pay).
>         Daily rate = Monthly Salary x 12 / --divisor (default 365).
> Output: Excel with "Provision" (daily rate, provision per employee), "Summary"
>         (total, opening provision if given, movement) and "Check" (rows with
>         negative days, missing salary, or days above --max-days).
>         --opening gives last period's provision so the movement entry is shown:
>           Dr Staff cost - leave pay / Cr Accrued leave pay (or the reverse).
> 
> Example
>     python leave_provision.py --input leave.xlsx --as-at 2026-12-31
>     python leave_provision.py --input leave.xlsx --divisor 260 --opening 85000 --max-days 30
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
| Unused Days | 必填 | `--days-col` |
| Monthly Salary | 必填 | `--salary-col` |
| Daily Rate | 可選 | `--rate-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--emp-col` | `Employee` | - |
| `--days-col` | `Unused Days` | - |
| `--salary-col` | `Monthly Salary` | - |
| `--rate-col` | `Daily Rate` | - |
| `--divisor` | `365` | days per year for daily rate (365 / 260 / 313) |
| `--opening` | `-` | provision at last period end |
| `--max-days` | `40` | - |
| `--as-at` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 28 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 33 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 61 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def main()`（第 72 行）

## 執行方式
```powershell
python store/tax_finance/leave_provision.py --input <值> --emp-col <值>
```
