# PDF 加浮水印 / 頁碼

- **檔案路徑**：`store/invoice_pdf/pdf_stamp.py`
- **分類**：🧾 發票 / PDF
- **規模**：146 行 · 6287 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
每頁加斜放中英文浮水印（例如 機密、DRAFT）及 / 或頁尾頁碼。

> **程式碼內註解（Docstring）**：
> PDF 加浮水印 / 頁碼
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）。
>       --text 浮水印文字，支援中文；--page-numbers 頁尾加「1 / 12」。兩樣可以一齊用。
> 輸出：<檔名>_stamped.pdf，原檔唔會改動。
> 注意：浮水印只係提示，有 PDF 編輯軟件嘅人可以移除。
> 
> 例子
>     python pdf_stamp.py --pdf report.pdf --text 機密
>     python pdf_stamp.py --pdf report.pdf --page-numbers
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
- `PIL` — 第三方功能套件
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--text` | `-` | 浮水印文字，例如 機密 / DRAFT |
| `--opacity` | `0.2` | 浮水印深淺 0.05 至 1 |
| `--page-numbers` | `-` | 頁尾加頁碼 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 43 行）
- 函式 `def text_mask(text, opacity)`（第 59 行） — 斜放文字嘅透明度圖；用圖片先可以支援中文字。
- 函式 `def image_object(width, height, space, data)`（第 79 行）
- 函式 `def overlay(width, height, mask, label)`（第 90 行） — 同頁面一樣大嘅透明頁，只有浮水印同頁碼。
- 函式 `def main()`（第 116 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_stamp.py --pdf <值> --text <值>
```
