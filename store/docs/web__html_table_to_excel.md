# 公開網頁 HTML 表格一鍵轉 Excel

- **檔案路徑**：`store/web/html_table_to_excel.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：91 行 · 3310 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
貼上網頁 URL，自動用 `read_html` 提取表格並另存 `.xlsx`。

> **程式碼內註解（Docstring）**：
> Turn every HTML table on a public web page into an Excel sheet (covers py_scr_06).
> 
>     python html_table_to_excel.py --url "https://<public page with tables>"
>     python html_table_to_excel.py --url "<page>" --match "Exchange Rate" --out rates.xlsx
>     python html_table_to_excel.py --file saved_page.html        (a page you saved from the browser)
> 
> --match keeps only tables that contain that text. Numbers like "1,234.50"
> and "(1,234.50)" are converted to real numbers (--keep-text to switch off).
> Sheet "Index" lists each table, its size and the first header cells.
> robots.txt is checked; a page that needs a login cannot be read - save it
> from your browser and use --file instead.
> 
> Dependencies: pandas, lxml, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `t.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `io`, `re`, `sys`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--match` | `-` | - |
| `--keep-text` | `-` | - |
| `--out` | `web_tables.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 29 行）
- 函式 `def to_num(s)`（第 39 行）
- 函式 `def main()`（第 52 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/html_table_to_excel.py --url <值> --file <值>
```
