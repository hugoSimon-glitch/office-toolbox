# 網站連結死鏈 (404 Broken Link) 檢查

- **檔案路徑**：`store/web/broken_link_checker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：138 行 · 5717 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查網頁所有超連結狀態碼，列出失效網址報表。

> **程式碼內註解（Docstring）**：
> Check every link on a web page (or a small site) and list the broken ones (covers py_scr_09).
> 
>     python broken_link_checker.py --url "https://<your site>/"
>     python broken_link_checker.py --url "https://<your site>/" --depth 1 --same-site-only
> 
> * collects <a href>, plus <img src>, <script src>, <link href> with --assets
> * each link is tested with HEAD (falls back to GET when HEAD is refused)
> * status 400+ or a connection error = broken; 3xx redirects are followed
>   and reported with the final URL
> * --depth 1 also opens the pages on the same site linked from the start
>   page and checks their links (max --max-pages pages)
> * polite: robots.txt honoured for pages it opens, 0.5 s pause, 10 parallel
>   checks at most, generic user agent; mailto:, tel:, javascript: skipped
> Output: link_report.xlsx (or .csv) - Page, Link text, URL, Status, Final URL,
>         Note; broken rows first.
> Best used on your own websites - checking other
> people's sites at scale may breach their terms.
> 
> Dependencies: requests, beautifulsoup4 (pandas optional for .xlsx)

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
- **Python 標準庫**：`argparse`, `concurrent`, `csv`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--depth` | `0` | - |
| `--max-pages` | `30` | - |
| `--same-site-only` | `-` | check only links on the same site |
| `--assets` | `-` | - |
| `--out` | `link_report.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 36 行）
- 函式 `def links_on(page, html, assets)`（第 49 行）
- 函式 `def check(url, session)`（第 64 行）
- 函式 `def main()`（第 76 行）

## 執行方式
```powershell
python store/web/broken_link_checker.py --url <值> --depth <值>
```
