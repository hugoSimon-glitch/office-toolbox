# IFRS 16 租賃負債與使用權資產攤銷表

- **檔案路徑**：`store/tax_finance/ifrs16_lease_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：170 行 · 8852 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按租期與折現率自動計出每月利息、本金償還與 ROU 折舊表。

> **程式碼內註解（Docstring）**：
> IFRS 16 租賃負債與使用權資產攤銷表 (covers py2_acc_01)
> 
> Builds the lease liability and right-of-use (ROU) asset schedule for one lease.
> 
> Input : command-line lease terms (no input file needed)
>           --payment   fixed payment per period (HKD)
>           --months    lease term in months
>           --rate      annual discount rate (incremental borrowing rate), e.g. 5 for 5%
>           --start     commencement date YYYY-MM-DD
>           --timing    arrears (paid at month end, default) or advance (paid at month start)
>           --idc       initial direct costs added to ROU (optional)
>           --prepaid   lease payments made before commencement, added to ROU (optional)
>           --incentive lease incentives received, deducted from ROU (optional)
>         Monthly rate = annual rate / 12 (use --effective for (1+r)^(1/12)-1).
> Output: Excel with
>           "Summary"   initial liability, initial ROU, total interest, total depreciation
>           "Liability" month, opening, interest, payment, closing
>           "ROU"       month, opening NBV, depreciation (straight-line over term), closing NBV
>           "Journal"   initial recognition entry + monthly entries summarised by year
>         The last period's interest is adjusted so the liability ends at exactly 0.00.
> 
> Example
>     python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01
>     python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01 --timing advance --idc 20000 --out lease_shop.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payment` | `-` | - |
| `--months` | `-` | - |
| `--rate` | `-` | annual %%, e.g. 5 |
| `--start` | `-` | YYYY-MM-DD |
| `--timing` | `arrears` | - |
| `--idc` | `0.0` | - |
| `--prepaid` | `0.0` | - |
| `--incentive` | `0.0` | - |
| `--effective` | `-` | monthly rate = (1+r)^(1/12)-1 |
| `--out` | `ifrs16_schedule.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def add_months(d, n)`（第 74 行）
- 函式 `def build(payment, months, annual_rate, start, timing, idc, prepaid, incentive, effective)`（第 79 行）
- 函式 `def main()`（第 120 行）

## 執行方式
```powershell
python store/tax_finance/ifrs16_lease_schedule.py --payment <值> --months <值>
```
