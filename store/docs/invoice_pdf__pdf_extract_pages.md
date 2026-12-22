# PDF 抽頁 / 刪頁 / 每 N 頁拆分

- **檔案路徑**：`store/invoice_pdf/pdf_extract_pages.py`
- **分類**：🧾 發票 / PDF
- **規模**：113 行 · 4259 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽出或刪走指定頁，或者每 N 頁拆成一份。

> **程式碼內註解（Docstring）**：
> PDF 抽頁 / 刪頁 / 每 N 頁拆分
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）。
>       --pages 頁碼，例如 1-3,5,8-（8- 即第 8 頁至最後），次序可以自訂。
>       --remove 刪走嗰啲頁，保留其餘。
>       --every N 唔理 --pages，每 N 頁拆成一份。
> 輸出：<檔名>_pages.pdf，或者 <檔名>_split 資料夾。原檔唔會改動。
> 
> 例子
>     python pdf_extract_pages.py --pdf report.pdf --pages 1-3,8-
>     python pdf_extract_pages.py --pdf report.pdf --pages 2 --remove
>     python pdf_extract_pages.py --pdf scans.pdf --every 2
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5,8- |
| `--remove` | `-` | 刪走以上頁碼，保留其餘 |
| `--every` | `-` | 每 N 頁拆成一份 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 43 行）
- 函式 `def parse_pages(spec, total)`（第 56 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_extract_pages.py --pdf <值> --pages <值>
```
