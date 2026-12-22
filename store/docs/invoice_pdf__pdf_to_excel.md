# PDF 表格 / 文字轉 Excel

- **檔案路徑**：`store/invoice_pdf/pdf_to_excel.py`
- **分類**：🧾 發票 / PDF
- **規模**：140 行 · 5669 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽出 PDF 內所有表格及文字到 Excel，金額自動變數字。

> **程式碼內註解（Docstring）**：
> PDF 表格 / 文字轉 Excel
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部。
> 輸出：<檔名>.xlsx：「表格清單」、每個表格一張工作表、「全部文字」。
>       1,234.50 同 (500.00) 會變數字；單據編號、0 字頭編號會保留文字。
> 注意：掃描 PDF 只有圖片，冇文字可以抽，程式會話你知邊幾頁。轉完請核對總數。
>       銀行月結單請用「銀行月結單 PDF 自動提取交易轉 Excel」。
> 
> 例子
>     python pdf_to_excel.py --pdf invoice.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
**讀取 / 輸入來源**：
- `pdfplumber.open()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pdfplumber` — 提取 PDF 表格與文字
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5（留空 = 全部） |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def new_path(src, name, out)`（第 35 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 46 行）
- 函式 `def parse_pages(spec, total)`（第 59 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def write_sheet(ws, rows)`（第 76 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def to_number(text)`（第 92 行） — 只轉換明顯係金額 / 數量嘅文字，避免改壞編號。
- 函式 `def main()`（第 103 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_to_excel.py --pdf <值> --pages <值>
```
