# PDF 壓縮瘦身

- **檔案路徑**：`store/invoice_pdf/pdf_compress.py`
- **分類**：🧾 發票 / PDF
- **規模**：101 行 · 4051 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
縮細 PDF 內嘅大圖，方便電郵；文字同向量圖保持清晰。

> **程式碼內註解（Docstring）**：
> PDF 壓縮瘦身
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--quality JPG 質素（越低越細）；--max-px 圖片最長邊像素。
> 輸出：<檔名>_small.pdf；如果壓唔細就唔會輸出。原檔唔會改動。
> 注意：掃描文件壓縮後請放大檢查細字，重要正本請保留原檔。
> 
> 例子
>     python pdf_compress.py --pdf scans.pdf
>     python pdf_compress.py --pdf scans.pdf --quality 45 --max-px 1400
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
- `out.write_bytes()` 輸出報表或檔案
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
| `--quality` | `60` | 圖片質素 20 至 95 |
| `--max-px` | `1800` | 圖片最長邊像素 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 25 行）
- 函式 `def new_path(src, name, out)`（第 30 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 41 行）
- 函式 `def main()`（第 54 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_compress.py --pdf <值> --quality <值>
```
