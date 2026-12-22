# 競爭對手服務/定價頁面變更通知

- **檔案路徑**：`store/web/page_change_monitor.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：160 行 · 6285 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
對比上次快照，偵測網頁文字或價格改動並輸出差異。

> **程式碼內註解（Docstring）**：
> 競爭對手服務/定價頁面變更通知 (covers py2_scr_05)
> 
> Input : --url (repeat for several pages) or --urls-file, public pages only
>         (robots.txt is checked, no login). --keep-numbers lists price changes.
>         Each run saves the visible text of each page as a snapshot.
> Output: in --dir (default "page_snapshots"):
>           <page>.txt          latest snapshot
>           <page>_<date>.html  side-by-side diff (only when the text changed)
>           changes_log.csv     one line per page per run: changed yes/no, lines
>                               added / removed, prices that appeared or disappeared
>         Exit code 1 when any page changed, so a scheduled task can alert you.
> 
> Example
>     python page_change_monitor.py --url "https://<competitor>/pricing"
>     python page_change_monitor.py --urls-file watch.txt --dir snapshots
> 
> Dependencies: requests (difflib and html.parser are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--urls-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --url

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `rep.write_text()` 輸出報表或檔案
- `snap.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `difflib`, `hashlib`, `html`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--urls-file` | `-` | - |
| `--dir` | `page_snapshots` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 類別 `class TextOnly`（第 67 行）— 方法：`__init__()`, `handle_starttag()`, `handle_endtag()`, `handle_data()`
- 函式 `def allowed(url)`（第 36 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 53 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def visible_text(html)`（第 89 行）
- 函式 `def slug(url)`（第 96 行）
- 函式 `def main()`（第 101 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/page_change_monitor.py --url <值> --urls-file <值>
```
