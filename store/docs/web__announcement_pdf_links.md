# 上市公司公告 / 財報 PDF 連結收集

- **檔案路徑**：`store/web/announcement_pdf_links.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：107 行 · 4550 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開公告標題、日期及 PDF 下載連結成清單。

> **程式碼內註解（Docstring）**：
> Collect announcement titles, dates and PDF links from a public listing page (covers py_scr_03).
> 
> Point it at a public page that lists announcements / reports (a company's
> investor-relations page, a regulator's publication list, a search result
> page you opened in your browser) and it lists every PDF link with:
>     title (link text, or the row text around it), date found in the same
>     row / list item, absolute PDF URL, file name
> --keyword "annual report"  keeps only matching titles
> --next-text "Next"         follows the "Next" link up to --max-pages pages
> Output: announcements.xlsx (or .csv). Nothing is downloaded - use
> web_attachment_downloader.py with the list if you want the files.
> 
> Respect the site's terms: some exchanges' / data vendors' sites forbid
> automated collection - check before use. robots.txt is honoured, 2 s pause
> between pages, no login.
> 
> Example
>     python announcement_pdf_links.py --url "<public IR / announcement page>" --keyword "results" --max-pages 3
> 
> Dependencies: requests, beautifulsoup4 (pandas optional, only for .xlsx output)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填網址

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--keyword` | `-` | - |
| `--next-text` | `-` | text of the next-page link, e.g. Next or 下一頁 |
| `--max-pages` | `1` | - |
| `--out` | `announcements.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 39 行）
- 函式 `def main()`（第 49 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/announcement_pdf_links.py --url <值> --keyword <值>
```
