# 批量產生標準發票 / 收據 Word 檔

- **檔案路徑**：`store/invoice_pdf/invoice_receipt_generator.py`
- **分類**：🧾 發票 / PDF
- **規模**：187 行 · 7721 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取訂單表格自動生成含明細表格嘅正式收據文件。

> **程式碼內註解（Docstring）**：
> Generate invoices / receipts as Word files from an order table (covers py_doc_02).
> 
> Input : Excel/CSV, one row per line item:
>           Doc No, Date, Customer, Address, Description, Qty, Unit Price
>         (optional: Email, Due Date, Discount %).
>         Rows with the same Doc No become one document.
> Output: <out-dir>/<Doc No>_<Customer>.docx with
>           company block (edit COMPANY below), title INVOICE or RECEIPT,
>           customer / document details, a line-item table
>           (No., Description, Qty, Unit price, Amount), Subtotal, Discount,
>           Total, amount in words (English), payment / footer notes.
>         --pdf also saves a PDF if LibreOffice ("soffice") is installed;
>         otherwise use Word (or VBA mod_Batch_PDF) to convert.
> 
> Example
>     python invoice_receipt_generator.py --input orders_dec.xlsx --type invoice
>     python invoice_receipt_generator.py --input receipts.xlsx --type receipt --out-dir receipts
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 同一個 Doc No 嘅列會變成一張單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Doc No | 必填 | `--doc-col` |
| Date | 必填 | - |
| Customer | 必填 | - |
| Description | 必填 | - |
| Qty | 必填 | - |
| Unit Price | 必填 | - |
| Address | 可選 | - |
| Due Date | 可選 | - |
| Discount % | 可選 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `shutil`, `subprocess`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--type` | `invoice` | - |
| `--doc-col` | `Doc No` | - |
| `--out-dir` | `invoices` | - |
| `--pdf` | `-` | also convert to PDF with LibreOffice if installed |

## 程式結構
- 函式 `def words(n)`（第 46 行）
- 函式 `def amount_in_words(x)`（第 61 行）
- 函式 `def num(v)`（第 69 行）
- 函式 `def money(x)`（第 74 行）
- 函式 `def build(doc_no, g, kind)`（第 78 行）
- 函式 `def main()`（第 149 行）

## 自動檢查注意點
- ⚠️ 會呼叫外部系統指令（`subprocess.run`）。

## 執行方式
```powershell
python store/invoice_pdf/invoice_receipt_generator.py --input <值> --type <值>
```
