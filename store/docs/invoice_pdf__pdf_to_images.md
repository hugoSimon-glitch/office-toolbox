# PDF 轉圖片 (PNG / JPG)

- **檔案路徑**：`store/invoice_pdf/pdf_to_images.py`
- **分類**：🧾 發票 / PDF
- **規模**：95 行 · 3443 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每頁轉成圖片，方便貼入 Word、PPT 或者電郵。

> **程式碼內註解（Docstring）**：
> PDF 轉圖片 (PNG / JPG)
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部；--dpi 150 一般夠用，列印用 300。
> 輸出：<檔名>_images 資料夾。
> 
> 例子
>     python pdf_to_images.py --pdf report.pdf --pages 1-3 --dpi 200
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
- `pypdfium2` — 第三方功能套件
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5（留空 = 全部） |
| `--dpi` | `150` | 解像度 72 至 600 |
| `--format` | `png` | png 或 jpg |
| `--out` | `-` | 輸出資料夾名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 23 行）
- 函式 `def new_path(src, name, out)`（第 28 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 39 行）
- 函式 `def parse_pages(spec, total)`（第 52 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def main()`（第 69 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_to_images.py --pdf <值> --pages <值>
```
