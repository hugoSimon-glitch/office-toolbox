# 發票 PDF 輸出內容核對

- **檔案路徑**：`store/invoice_pdf/invoice_pdf_verify.py`
- **分類**：🧾 發票 / PDF
- **規模**：256 行 · 12028 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由系統產生嘅 PDF 發票抽取編號、日期同總額，對返系統交易明細。

> **程式碼內註解（Docstring）**：
> 發票 PDF 輸出內容核對 (covers n300_py_087)
> 
> 由系統產生嘅 PDF 發票抽取編號、日期同總額，對返系統交易明細。
> 
> Input :
>     --folder     PDF 發票資料夾（必填）
>     --invoices   系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Invoice_PDF_Check.xlsx，工作表：Check、Unmatched PDF；只支援有文字嘅 PDF，掃描圖要先做 OCR
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python invoice_pdf_verify.py --folder folder --invoices invoices.xlsx
> 
> Dependencies: pandas, openpyxl, pypdf

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 發票資料夾

**2. 第一張工作表（名稱任意）**（參數 `--invoices`，必須）
- 系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Invoice | 必填 | 發票編號、Invoice No |
| Amount | 必填 | 金額 |
| Date | 可選 | 日期 |
| Customer | 可選 | 客戶 |

**唔同名點算**：欄名唔同：填 --map，例如 Invoice=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | PDF 發票資料夾（必填） |
| `--invoices` | `-` | 系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 115 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def files(folder)`（第 128 行）
- 函式 `def out_path(out, src, name)`（第 139 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 151 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 191 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 239 行）

## 執行方式
```powershell
python store/invoice_pdf/invoice_pdf_verify.py --folder <值> --invoices <值>
```
