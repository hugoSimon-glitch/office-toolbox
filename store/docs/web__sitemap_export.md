# Sitemap.xml 網站全頁清單匯出

- **檔案路徑**：`store/web/sitemap_export.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：186 行 · 8412 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取網站 sitemap 並匯出全部 URL 與最後更新日期。

> **程式碼內註解（Docstring）**：
> Sitemap.xml 網站全頁清單匯出 (covers py2_scr_08)
> 
> Input : --url  a site home page (sitemaps are found from robots.txt "Sitemap:"
>                lines, else /sitemap.xml) or a sitemap URL directly
>         --file a sitemap .xml (or .xml.gz) saved on your computer
>         Sitemap index files are followed (up to --max-sitemaps). Public only.
> Output: Excel (--out) with
>           "URLs"     URL, Last Modified, Change Freq, Priority, Sitemap
>           "Summary"  URL count per sitemap and per top-level folder,
>                      pages modified in the last 30 / 90 days
> 
> Example
>     python sitemap_export.py --url "https://<your or public site>/"
>     python sitemap_export.py --url "https://<site>/sitemap_index.xml" --out site_pages.xlsx
>     python sitemap_export.py --file sitemap.xml
> 
> Dependencies: requests, lxml, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅 sitemap .xml；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `gzip`, `pathlib`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--max-sitemaps` | `50` | - |
| `--pause` | `1.0` | - |
| `--out` | `sitemap_urls.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 33 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 50 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 61 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 89 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 100 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def parse(raw)`（第 109 行）
- 函式 `def main()`（第 126 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/sitemap_export.py --url <值> --file <值>
```
