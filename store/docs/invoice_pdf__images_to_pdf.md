# 圖片 / 單據相轉 PDF

- **檔案路徑**：`store/invoice_pdf/images_to_pdf.py`
- **分類**：🧾 發票 / PDF
- **規模**：106 行 · 4076 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 JPG / PNG 單據相合併成一份 A4 PDF，自動轉正手機相。

> **程式碼內註解（Docstring）**：
> 圖片 / 單據相轉 PDF
> 
> 輸入：--files 圖片檔名，用 ; 分隔；留空就用整個 --folder（預設 data_in）。支援 JPG、PNG、TIFF、BMP、WEBP。
> 輸出：Images.pdf，每張圖一頁 A4，橫相會自動用橫向頁。
> 注意：iPhone 嘅 HEIC 相要先轉成 JPG。
> 
> 例子
>     python images_to_pdf.py --folder receipts --out Receipts_Dec.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--files`，同其他來源揀一樣）
- 圖片檔，用 ; 分隔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- 圖片資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--files` | `-` | 圖片檔名，用 ; 分隔（留空 = 整個資料夾） |
| `--folder` | `data_in` | 資料夾 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 24 行）
- 函式 `def new_path(src, name, out)`（第 29 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def find_files(names, folder, exts)`（第 40 行） — --files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。
- 函式 `def a4_page(img)`（第 64 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/invoice_pdf/images_to_pdf.py --files <值> --folder <值>
```
