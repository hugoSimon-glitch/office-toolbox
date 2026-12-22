# Word 薪資單 (Payslip) 批量個人化生成

- **檔案路徑**：`store/tax_finance/payslip_generator.py`
- **分類**：💰 稅務 / 財務
- **規模**：157 行 · 7692 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取 Payroll Excel 逐個員工生成獨立加密或標準 Word 糧單。

> **程式碼內註解（Docstring）**：
> Word 薪資單 Payslip 批量個人化生成 (covers py2_doc_10)
> 
> Input : --payroll Excel/CSV, one row per employee. Required columns:
>           Employee ID, Name, Basic Salary
>         Optional columns (shown when present and not zero):
>           Position, Department, Pay Period, Pay Date, Bank Account (only the
>           last 4 digits are printed), Allowance, Overtime, Commission, Bonus,
>           Other Earnings, Employee MPF, Leave Deduction, Other Deductions,
>           Employer MPF (shown for information), Annual Leave Balance
>         Any other column whose name starts with "+ " is added as an earning
>         and "- " as a deduction, e.g. "+ Travel Allowance", "- Advance Repaid".
>         Net Pay = earnings - deductions, rounded to 2 decimals. If the file has
>         its own "Net Pay" column, the two are compared and differences listed.
> Output: one .docx per employee in --out-dir (default "payslips"), named
>         <Pay Period>_<Employee ID>_<Name>.docx, plus payslip_check.csv.
>         Each payslip has the company name, "PRIVATE AND CONFIDENTIAL", the
>         employee details, an earnings / deductions table and net pay.
>         About passwords: python-docx cannot encrypt a Word file. To protect the
>         files, use Word's File > Info > Protect Document > Encrypt with Password,
>         or send them through your company's secure channel.
> 
> Example
>     python payslip_generator.py --payroll payroll_2026_12.xlsx --company "ABC Limited" --period "December 2026"
>     python payslip_generator.py --payroll payroll.csv --company "ABC Limited" --only E003,E007
> 
> Dependencies: python-docx, pandas (openpyxl to read Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payroll`，必須）
- 「+ 」開頭嘅欄當收入、「- 」開頭當扣款

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee ID | 必填 | - |
| Name | 必填 | - |
| Basic Salary | 必填 | - |
| Position | 可選 | - |
| Department | 可選 | - |
| Pay Period | 可選 | - |
| Pay Date | 可選 | - |
| Bank Account | 可選 | - |
| Allowance | 可選 | - |
| Overtime | 可選 | - |
| Commission | 可選 | - |
| Bonus | 可選 | - |
| Other Earnings | 可選 | - |
| Employee MPF | 可選 | - |
| Leave Deduction | 可選 | - |
| Other Deductions | 可選 | - |
| Employer MPF | 可選 | - |
| Annual Leave Balance | 可選 | - |
| Net Pay | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payroll` | `-` | - |
| `--company` | `-` | - |
| `--period` | `-` | shown when the file has no Pay Period column |
| `--only` | `-` | comma list of Employee IDs |
| `--out-dir` | `payslips` | - |

## 程式結構
- 函式 `def num(v)`（第 44 行）
- 函式 `def text(v)`（第 49 行）
- 函式 `def money_row(t, label, amount, bold)`（第 53 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/tax_finance/payslip_generator.py --payroll <值> --company <值>
```
