# 香港薪資與強積金 (MPF) 供款自動核對

- **檔案路徑**：`store/tax_finance/mpf_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：140 行 · 5531 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據員工月薪自動計出 5% 僱主/僱員 MPF 供款（自動套用 $7,100 下限及 $30,000 上限），並與現有 Payroll 表比對有冇計錯。

> **程式碼內註解（Docstring）**：
> HK MPF mandatory contribution check for monthly payroll (covers idea_mpf_payroll).
> 
> Rules used (MPFA website, checked Dec 2026 - change the constants if the
> levels are revised):
>     relevant income (RI) minimum 7,100 / maximum 30,000 per month, rate 5%
>     Employer (ER): 5% x min(RI, 30,000) - payable even when RI < 7,100
>     Employee (EE): 0 when RI < 7,100, else 5% x min(RI, 30,000)  (max 1,500 each)
>     EE contribution holiday: first 30 days of employment + rest of that wage
>     period (calendar month assumed) -> expected EE = 0.
> Not handled (flagged "CHECK"): part-month pro-rata levels, non-monthly
> wage periods, voluntary contributions.
> 
> Input : payroll Excel/CSV with employee, relevant income, ER and EE as booked,
>         optional employment start date.
> Output: Excel copy with Expected ER / EE, differences and notes; sheet
>         "Differences" lists only the rows that do not agree.
> 
> Example
>     python mpf_check.py --input payroll_2026_12.xlsx --month 2026-12
> 
> Default columns (change with options): Employee, RI, ER, EE, Start Date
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
| Employee | 必填 | `--emp-col` |
| RI | 必填 | `--ri-col` |
| ER | 必填 | `--er-col` |
| EE | 必填 | `--ee-col` |
| Start Date | 可選 | `--start-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `bad.to_excel()` 輸出報表或檔案
- `out_df.to_excel()` 輸出報表或檔案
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
| `--sheet` | `-` | - |
| `--month` | `-` | payroll month yyyy-mm |
| `--emp-col` | `Employee` | - |
| `--ri-col` | `RI` | - |
| `--er-col` | `ER` | - |
| `--ee-col` | `EE` | - |
| `--start-col` | `Start Date` | optional; ignored if missing |
| `--out` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 40 行）
- 函式 `def num(v)`（第 47 行）
- 函式 `def expected(ri, start, p_start, p_end)`（第 52 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/tax_finance/mpf_check.py --input <值> --sheet <值>
```
