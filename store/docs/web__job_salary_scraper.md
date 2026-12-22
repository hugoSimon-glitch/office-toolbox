# 招聘網站會計/財務職位薪酬市場抓取

- **檔案路徑**：`store/web/job_salary_scraper.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：210 行 · 10036 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統計職位要求技能、年資同薪金範圍匯出 Excel。

> **程式碼內註解（Docstring）**：
> 招聘網站會計/財務職位薪酬市場抓取 (covers py2_scr_03)
> 
> Collects job ads from a public job-search results page you choose and sums up
> salary ranges, years of experience and skills asked for. No site is built in.
> Many job boards forbid automated reading in their terms or robots.txt: the
> script stops when robots.txt says no, and you should only use it on a site
> whose terms allow it. It never logs in.
> 
> Input : --url        a public search-results page, e.g. accountant jobs in HK
>         --card       CSS selector for one job card on that page (e.g. "article")
>         --title / --company / --salary / --link   CSS selectors inside a card
>         --next       CSS selector of the "next page" link (optional), --pages N
>         --detail     also open each job's own page to read the full text for skills
>         --skills     words to count, default: Excel,SAP,Oracle,Xero,HKFRS,IFRS,
>                      audit,tax,payroll,VBA,Python,Power BI,CPA,HKICPA,ACCA,Cantonese,Mandarin
> Output: Excel (--out) with
>           "Jobs"    title, company, salary text, min / max monthly HKD, years, link
>           "Salary"  count, median min, median max, by job title keyword
>           "Skills"  how many ads mention each skill
>         Salary text like "HK$25,000 - 35,000/month", "$30K-$40K", "HKD 480,000 p.a."
>         is turned into monthly HKD (annual / 12).
> 
> Example
>     python job_salary_scraper.py --url "https://<job site>/search?q=accountant" --card "article" --title "h2" --company ".company" --salary ".salary" --link "a"
>     python job_salary_scraper.py --file saved_results.html --card ".job" --title ".title" --salary ".pay"
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--card` | `-` | - |
| `--title` | `-` | - |
| `--company` | `-` | - |
| `--salary` | `-` | - |
| `--link` | `a` | - |
| `--next` | `-` | - |
| `--pages` | `1` | - |
| `--detail` | `-` | - |
| `--skills` | `-` | - |
| `--pause` | `2.0` | - |
| `--out` | `job_salary.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 43 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 60 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 71 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 99 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 110 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def parse_salary(text)`（第 121 行）
- 函式 `def years(text)`（第 138 行）
- 函式 `def pick(card, sel)`（第 143 行）
- 函式 `def main()`（第 150 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/job_salary_scraper.py --url <值> --file <值>
```
