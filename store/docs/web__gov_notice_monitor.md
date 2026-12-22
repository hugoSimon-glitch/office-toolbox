# 香港政府公告 / 稅務局新聞監察

- **檔案路徑**：`store/web/gov_notice_monitor.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：162 行 · 7073 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
定期檢查 IRD / GovHK 最新稅務通告並匯出摘要。

> **程式碼內註解（Docstring）**：
> Watch HK Government / IRD announcement pages or RSS feeds for new tax items (covers py_scr_02).
> 
> Give one or more public sources with --source (repeat it) or a sources.txt
> file (one URL per line). Each source may be:
>   * an RSS / Atom feed URL (most GovHK news pages offer one - look for the
>     RSS icon on the site and copy its link), or
>   * a normal HTML "What's New" / press-release list page - every link on
>     the page is treated as an item (filter with --keywords)
> Items are filtered by --keywords (any match in the title; default covers
> profits tax, salaries tax, IRD, MPF, stamp duty, BIR, tax return ...),
> compared with seen_items.json from the previous run, and only NEW items
> are written to:
>     notices_<date>.md   (Markdown digest: title, date, link, source)
>     notices_log.csv     (all new items appended)
> Run it weekly (Task Scheduler) - first run lists everything currently on
> the pages and marks it as seen.
> 
> Polite by design: robots.txt checked, generic user agent, 2 s pause
> between sources, no login, nothing downloaded except the page itself.
> 
> Example
>     python gov_notice_monitor.py --source "<IRD what's new page URL>" --source "<GovHK press release RSS URL>"
>     python gov_notice_monitor.py --sources-file sources.txt --keywords "profits tax,BIR51,provisional tax"
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--sources-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --source

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `state_path.write_text()` 輸出報表或檔案
- `write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `json`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--source` | `-` | - |
| `--sources-file` | `-` | - |
| `--keywords` | `-` | - |
| `--state` | `seen_items.json` | - |
| `--out-dir` | `.` | - |

## 程式結構
- 函式 `def allowed(url)`（第 47 行）
- 函式 `def fetch(url)`（第 57 行）
- 函式 `def parse_feed(text)`（第 64 行）
- 函式 `def parse_html(text, base)`（第 89 行）
- 函式 `def main()`（第 102 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/gov_notice_monitor.py --source <值> --sources-file <值>
```
