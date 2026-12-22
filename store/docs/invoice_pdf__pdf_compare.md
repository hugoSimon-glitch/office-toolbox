# 兩份 PDF 文字差異比較

- **檔案路徑**：`store/invoice_pdf/pdf_compare.py`
- **分類**：🧾 發票 / PDF
- **規模**：112 行 · 4299 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊版本 PDF（例如合約、報告），列出新增、刪除及修改嘅文字。

> **程式碼內註解（Docstring）**：
> 兩份 PDF 文字差異比較
> 
> 輸入：--old 舊版 PDF、--new 新版 PDF（放喺 data_in）。
> 輸出：PDF_Compare.xlsx：類型、舊頁碼、舊文字、新頁碼、新文字。
> 注意：只比較文字，圖片、簽名同排版改動唔會顯示。
> 
> 例子
>     python pdf_compare.py --old contract_v1.pdf --new contract_v2.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--old`，必須）
- 舊版 PDF

**2. 唔係工作表**（參數 `--new`，必須）
- 新版 PDF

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
- **Python 標準庫**：`argparse`, `difflib`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊版 PDF 檔名 |
| `--new` | `-` | 新版 PDF 檔名 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def new_path(src, name, out)`（第 33 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 44 行）
- 函式 `def write_sheet(ws, rows)`（第 57 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def read_lines(path)`（第 73 行）
- 函式 `def main()`（第 82 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_compare.py --old <值> --new <值>
```
