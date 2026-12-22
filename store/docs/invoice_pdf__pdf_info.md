# PDF 資料夾清單（頁數 / 密碼 / 掃描檢查）

- **檔案路徑**：`store/invoice_pdf/pdf_info.py`
- **分類**：🧾 發票 / PDF
- **規模**：112 行 · 4431 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出資料夾內每份 PDF 嘅頁數、大小、有冇密碼及係咪掃描檔。

> **程式碼內註解（Docstring）**：
> PDF 資料夾清單（頁數 / 密碼 / 掃描檢查）
> 
> 輸入：--folder 資料夾（預設 data_in）。
> 輸出：PDF_List.xlsx：檔名、頁數、KB、狀態、紙張大小、標題。
>       「冇文字」即首 3 頁搵唔到文字，多數係掃描檔，要 OCR 先可以搜尋或轉 Excel。
> 
> 例子
>     python pdf_info.py --folder contracts
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `data_in` | 資料夾 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def find_files(names, folder, exts)`（第 43 行） — --files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。
- 函式 `def write_sheet(ws, rows)`（第 63 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def main()`（第 79 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_info.py --folder <值> --out <值>
```
