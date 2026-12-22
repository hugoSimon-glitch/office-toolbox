# 銀行月結單 PDF 自動提取交易轉 Excel

- **檔案路徑**：`store/invoice_pdf/bank_statement_pdf_to_excel.py`
- **分類**：🧾 發票 / PDF
- **規模**：180 行 · 7306 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 pdfplumber 讀取銀行 e-Statement PDF，提取日期、摘要、存入、支出、結餘，並匯出乾淨 Excel 方便直接做 Bank Recon。

> **程式碼內註解（Docstring）**：
> 銀行月結單 PDF 自動提取交易轉 Excel (covers idea_bank_recon_pdf)
> 
> Input : a text-based bank e-Statement PDF (not a scanned image).
> 
> Reads the statement with pdfplumber and
> pulls out Date, Description, Deposit, Withdrawal, Balance.
> 
> How lines are read (works for most HK bank layouts):
>   * a transaction line starts with a date: 05/12/2026, 05-12-2026,
>     05 Dec 2026, 05DEC2026, 05 Dec (year taken from --year) or 2026-12-05
>   * the last 2-3 numbers on the line are amounts; the LAST one is the balance
>   * lines without a date are added to the previous description
>   * deposit vs withdrawal is decided from the change in balance
>     (more reliable than column positions); if a line has no balance the
>     single amount is put under "Amount (check)" for you to place
>   * "B/F", "Balance brought forward" lines set the opening balance
> Each row is checked: previous balance + deposit - withdrawal = balance.
> Rows that do not agree are coloured red in the "Check" column.
> 
> Output: <pdf name>.xlsx with sheet "Transactions" (+ "Raw lines" for audit trail)
> 
> Example
>     python bank_statement_pdf_to_excel.py --pdf HSBC_202612.pdf --year 2026
>     python bank_statement_pdf_to_excel.py --pdf stmt.pdf --password 1234 --mmdd   (US date order)
> 
> Dependencies: pdfplumber, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 文字版銀行月結單 PDF（掃描件唔得）

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pdfplumber.open()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pdfplumber` — 提取 PDF 表格與文字
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | - |
| `--password` | `None` | - |
| `--year` | `-` | year for dates like '05 Dec' |
| `--mmdd` | `-` | dates are MM/DD/YYYY (default DD/MM/YYYY) |
| `--opening-balance` | `None` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 52 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def parse_date(text, year, mmdd)`（第 57 行）
- 函式 `def to_num(s)`（第 74 行）
- 函式 `def read_lines(pdf_path, password)`（第 84 行）
- 函式 `def main()`（第 92 行）

## 執行方式
```powershell
python store/invoice_pdf/bank_statement_pdf_to_excel.py --pdf <值> --password <值>
```
