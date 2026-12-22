# 物業/租金成交價公開資料追蹤

- **檔案路徑**：`store/web/public_table_tracker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：210 行 · 9504 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
收集公開樓市租務或呎價紀錄成歷史比較表。

> **程式碼內註解（Docstring）**：
> 物業/租金成交價公開資料追蹤 (covers py2_scr_02)
> 
> Keeps a history of a public table of property sale or rent records and
> compares each run with the last one. No website is built in: choose a public
> source whose terms allow automated reading (for example a government open-data
> CSV, or a page that publishes a plain HTML table). The script checks robots.txt
> and never logs in.
> 
> Input : --url  a public page with an HTML table, or a direct .csv / .json link
>         --file the same saved on your computer
>         --match text that appears in the table you want (when the page has several)
>         --key-cols  columns that identify one record (e.g. "Estate,Block,Floor,Flat,Date")
>         --price-col and --area-col (saleable area, sq ft) to add price per sq ft
>         --group-col column to summarise by (e.g. District or Estate)
> Output: history workbook (--history, default property_history.xlsx) with
>           "History"  every record ever seen, with First Seen date
>           "New"      records that are new in this run
>           "Summary"  by group and run date: count, median price, median $/sq ft,
>                      and change vs the previous run
> 
> Example
>     python public_table_tracker.py --url "https://<open data>/transactions.csv" --key-cols "Estate,Flat,Date" --price-col Price --area-col Area --group-col District
>     python public_table_tracker.py --file rent_page.html --match "Monthly Rent" --price-col "Rent" --area-col "Saleable Area" --group-col Estate
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅 .html / .csv / .json，或者用 --url；表要有 --key-cols、--price-col 填嘅欄（可加 --area-col、--group-col）

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- `pd.read_json()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--match` | `-` | - |
| `--key-cols` | `-` | - |
| `--price-col` | `-` | - |
| `--area-col` | `-` | - |
| `--group-col` | `-` | - |
| `--history` | `property_history.xlsx` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 函式 `def allowed(url)`（第 42 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 59 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 70 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 98 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 109 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def html_tables(html, match)`（第 118 行）
- 函式 `def load(a)`（第 134 行）
- 函式 `def num(s)`（第 151 行）
- 函式 `def main()`（第 155 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/public_table_tracker.py --url <值> --file <值>
```
