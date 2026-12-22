# 網頁 PDF / Excel 附件批量下載器

- **檔案路徑**：`store/web/web_attachment_downloader.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：134 行 · 5611 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描指定網頁所有 `.pdf`/`.xlsx` 連結並一次下載整理。

> **程式碼內註解（Docstring）**：
> Download all PDF / Excel / Word attachments linked from a public page (covers py_scr_07).
> 
>     python web_attachment_downloader.py --url "https://<public page>" --out-dir downloads
>     python web_attachment_downloader.py --url "<page>" --types pdf --keyword "2026"
>     python web_attachment_downloader.py --list announcements.xlsx --url-col "PDF URL"   (from announcement_pdf_links.py)
> 
> * file types: --types "pdf,xlsx,xls,csv,docx,doc,zip" (default pdf,xlsx,xls,csv,docx)
> * --keyword keeps links whose text or file name contains it
> * files that already exist (same name and size) are skipped, so re-runs only
>   fetch new files; names are made safe for Windows
> * --max-mb skips anything bigger (default 50 MB); --pause seconds between files
> * a log downloads_log.csv records URL, file, size, status
> Public pages only: robots.txt honoured, no login, generic user agent.
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--list`，同其他來源揀一樣）
- 有網址清單先需要；否則用 --url

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PDF URL | 必填 | `--url-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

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
| `--list` | `-` | Excel/CSV with a column of file URLs |
| `--url-col` | `PDF URL` | - |
| `--types` | `pdf,xlsx,xls,csv,docx` | - |
| `--keyword` | `-` | - |
| `--out-dir` | `downloads` | - |
| `--max-mb` | `50` | - |
| `--pause` | `2.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 34 行）
- 函式 `def safe_name(url, text)`（第 48 行）
- 函式 `def collect_links(page, types, keyword)`（第 53 行）
- 函式 `def main()`（第 69 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`dest.unlink`），請小心使用。
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/web_attachment_downloader.py --url <值> --list <值>
```
