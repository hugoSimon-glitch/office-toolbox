# RSS 新聞摘要自動收集器

- **檔案路徑**：`store/web/rss_digest.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：150 行 · 5961 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取多個財經或科技 RSS 來源，整理成每日 Markdown 簡報。

> **程式碼內註解（Docstring）**：
> Daily Markdown news digest from several RSS / Atom feeds (covers py_scr_08).
> 
> Feeds: --feed URL (repeat) or feeds.txt, one per line; a line may start with
> a label:  "Tax news | https://example.org/rss.xml".
> For every feed the script reads the items published in the last --hours
> (default 24), optionally keeps only items matching --keywords, removes
> duplicates (same link or same title) and writes:
>     digest_<yyyy-mm-dd>.md   grouped by feed: title (link), time, 1-2 line summary
> Paste it into e-mail / Teams / Notion, or open in any Markdown viewer.
> Feeds are fetched politely (robots.txt, 1 s pause, generic user agent).
> 
> Example
>     python rss_digest.py --feeds-file feeds.txt --hours 24 --keywords "tax,IFRS,HKICPA,interest rate"
> 
> Dependencies: requests, lxml

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--feeds-file`，同其他來源揀一樣）
- 文字檔，每行一個 RSS 網址；或者用 --feed

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `email`, `html`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--feed` | `-` | - |
| `--feeds-file` | `-` | - |
| `--hours` | `24` | - |
| `--keywords` | `-` | - |
| `--out-dir` | `.` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行）
- 函式 `def parse_date(s)`（第 45 行）
- 函式 `def text_of(el, path)`（第 59 行）
- 函式 `def clean(s, n)`（第 64 行）
- 函式 `def read_feed(url)`（第 70 行）
- 函式 `def main()`（第 87 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/rss_digest.py --feed <值> --feeds-file <值>
```
