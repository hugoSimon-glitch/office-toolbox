# Journal Entry (JE) 借貸平衡檢查

- **檔案路徑**：`store/tax_finance/je_balance_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：103 行 · 4661 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按傳票編號分組核對 Debit 是否等於 Credit，標出不平衡單號。

> **程式碼內註解（Docstring）**：
> Journal entry Debit = Credit check per voucher (covers py_acc_05).
> 
> Input : ERP journal export (Excel/CSV). Either
>           * separate Debit and Credit columns (default: Debit, Credit), or
>           * one signed amount column: --amount-col Amount (Dr +, Cr -)
>         grouped by the voucher / journal number (default column: Journal No).
> Output: Excel with
>           "Unbalanced"  - journals where Dr <> Cr, with the difference
>           "Summary"     - every journal: lines, total Dr, total Cr, diff, status
>           "Lines"       - all lines with the journal status added
> 
> Example
>     python je_balance_check.py --input je_dec.xlsx
>     python je_balance_check.py --input gl.csv --journal-col Voucher --amount-col Amount
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 只有一欄正負金額就填 --amount-col，唔使 Debit、Credit

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Journal No | 必填 | `--journal-col` |
| Debit | 必填 | `--debit-col` |
| Credit | 必填 | `--credit-col` |
| （你用 --amount-col 填嘅欄名） | 可選 | `--amount-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `bad.to_excel()` 輸出報表或檔案
- `lines.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `s.to_excel()` 輸出報表或檔案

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
| `--journal-col` | `Journal No` | - |
| `--debit-col` | `Debit` | - |
| `--credit-col` | `Credit` | - |
| `--amount-col` | `-` | use one signed amount column instead of Debit/Credit |
| `--tolerance` | `0.005` | - |
| `--out` | `JE_Balance_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 28 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/tax_finance/je_balance_check.py --input <值> --sheet <值>
```
