# 網頁文字轉乾淨 Markdown 存檔

- **檔案路徑**：`store/web/web_to_markdown.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：183 行 · 6885 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
擷取文章主體文字、標題與段落並自動另存 `.md`。

> **程式碼內註解（Docstring）**：
> 網頁文字轉乾淨 Markdown 存檔 (covers py2_scr_01)
> 
> Input : one public page (--url), a list of pages (--urls-file, one URL per line),
>         or a page you saved from the browser (--file page.html).
>         The script checks robots.txt, waits between requests and never logs in.
> Output: one .md file per page in --out-dir (default "markdown"):
>           # page title, then headings, paragraphs, lists, block quotes,
>           simple tables and links, in reading order.
>         The main text is taken from <article> or <main> when the page has one,
>         otherwise from the <body> with menus, headers, footers, scripts and
>         forms removed. The source URL and date are written at the top.
> 
> Example
>     python web_to_markdown.py --url "https://<public article>"
>     python web_to_markdown.py --urls-file links.txt --out-dir notes --pause 2
>     python web_to_markdown.py --file saved_page.html
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--urls-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --url

**2. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `p.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--urls-file` | `-` | - |
| `--file` | `-` | - |
| `--out-dir` | `markdown` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 函式 `def allowed(url)`（第 33 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 50 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def inline(el)`（第 64 行）
- 函式 `def table_md(tb)`（第 84 行）
- 函式 `def block(el, out)`（第 96 行）
- 函式 `def to_markdown(html, source)`（第 133 行）
- 函式 `def safe_name(t)`（第 146 行）
- 函式 `def main()`（第 150 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/web_to_markdown.py --url <值> --urls-file <值>
```
