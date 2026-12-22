# 重複發票 / 重複報銷自動偵測

- **檔案路徑**：`store/invoice_pdf/duplicate_invoices.py`
- **分類**：🧾 發票 / PDF
- **規模**：128 行 · 5448 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查 AP / 報銷表格入面有冇「相同發票號碼」或「相同供應商 + 同金額 + 同日期」嘅疑似重複入帳項目。

> **程式碼內註解（Docstring）**：
> Possible duplicate AP invoices / expense claims (covers idea_dup_check).
> 
> Two tests:
>   1. same vendor + same invoice number   (spaces, "-", "/", "." and case ignored)
>   2. same vendor + same date + same amount (2 dp)
> Optional --near-days N: also flags same vendor + same amount within N days
> (catches an invoice keyed twice with a typo in the date).
> 
> Input : AP ledger / expense claim list (Excel or CSV)
> Output: Excel with "Suspects" (every suspect row, grouped, with the rule and
>         a group number) and "All" (all rows with a flag column).
> 
> Example
>     python duplicate_invoices.py --input ap_2026.xlsx
>     python duplicate_invoices.py --input claims.csv --vendor-col Claimant --inv-col "Receipt No" --near-days 3
> 
> Default columns: Vendor, Invoice, Date, Amount
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | `--vendor-col` |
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
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `sus.to_excel()` 輸出報表或檔案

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
| `--vendor-col` | `Vendor` | - |
| `--inv-col` | `Invoice` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--near-days` | `0` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Duplicate_Invoices.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def norm(s)`（第 37 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/invoice_pdf/duplicate_invoices.py --input <值> --sheet <值>
```
