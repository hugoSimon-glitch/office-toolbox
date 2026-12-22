# 每日外幣匯率自動抓取存 Excel

- **檔案路徑**：`store/web/fx_rates_scraper.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：129 行 · 5554 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開匯率網頁並追加紀錄到歷史匯率表。

> **程式碼內註解（Docstring）**：
> Fetch daily FX rates from a public web page and append them to a history file (covers py_scr_01).
> 
> Works with any public page that shows rates in an HTML table (e.g. your
> bank's public "exchange rates" page). You tell the script:
>     --url          the page
>     --match        a word that appears in the table you want (e.g. "USD")
>     --ccy-col      header (or 0-based number) of the currency column
>     --rate-cols    header(s) of the rate column(s) to keep, e.g. "Buy,Sell"
>     --currencies   only keep these, e.g. "USD,EUR,GBP,JPY,CNY"
> Each run appends today's rates (with the fetch time and source URL) to
> fx_history.xlsx (or .csv), skipping a currency already stored for the date
> - so it is safe to run more than once a day or from Task Scheduler.
> 
> Good manners built in: checks robots.txt, identifies itself, one request
> per run, no login. Use only pages whose terms allow automated reading;
> many banks / data vendors forbid it - check first.
> 
> Example
>     python fx_rates_scraper.py --url "https://<public rate page>" --match USD --ccy-col Currency --rate-cols "Buying,Selling" --currencies "USD,EUR,CNY"
> 
> Dependencies: requests, beautifulsoup4, pandas (+ lxml or html5lib for pandas.read_html; falls back to bs4)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填網址

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `hist.to_csv()` 輸出報表或檔案
- `hist.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--match` | `USD` | text that identifies the right table |
| `--ccy-col` | `0` | - |
| `--rate-cols` | `-` | comma separated headers (partial match ok) |
| `--currencies` | `-` | keep only these codes |
| `--history` | `fx_history.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行）
- 函式 `def fetch(url)`（第 51 行）
- 函式 `def tables_from_html(html)`（第 60 行）
- 函式 `def pick_col(df, spec)`（第 76 行）
- 函式 `def main()`（第 85 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/fx_rates_scraper.py --url <值> --match <值>
```
