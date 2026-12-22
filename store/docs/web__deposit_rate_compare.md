# 公開銀行定期存款利率比較表

- **檔案路徑**：`store/web/deposit_rate_compare.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：206 行 · 9043 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
彙整多間銀行公開定存年利率，排序找出最高回報。

> **程式碼內註解（Docstring）**：
> 公開銀行定期存款利率比較表 (covers py2_scr_06)
> 
> No bank is built in. You list the public rate pages you want in a source file;
> the script reads each page's rate table (robots.txt checked, no login) and lines
> the rates up by tenor. Pages that load their rates with JavaScript cannot be read
> this way: type those rates into the source file directly (Rate % column).
> 
> Input : --sources Excel/CSV with columns
>           Bank       name to show
>           URL        public page with an HTML rate table (blank if typed by hand)
>           Match      a word inside the right table, e.g. "HKD" or "港元" (optional)
>           Tenor      for hand-typed rows only, e.g. "3 months"
>           Rate %     for hand-typed rows only
>         --min-amount (optional) is only a note in the output; check each bank's
>         minimum deposit and promotional conditions yourself.
> Output: Excel (--out) with
>           "Rates"   Bank, Tenor (normalised to months), Rate %, Source
>           "Compare" tenor x bank table, best rate per tenor highlighted in "Best"
>           "Raw"     every table row read, for checking
> 
> Example
>     python deposit_rate_compare.py --sources fd_sources.xlsx
>     python deposit_rate_compare.py --sources fd_sources.csv --tenors 1,3,6,12 --out fd_2026_12.xlsx
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--sources`，必須）
- 有 URL 就唔使填 Tenor、Rate %；手填利率就兩樣都要

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Bank | 必填 | - |
| URL | 可選 | - |
| Match | 可選 | - |
| Tenor | 可選 | - |
| Rate % | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--sources` | `-` | - |
| `--tenors` | `1,3,6,12` | months to compare |
| `--pause` | `2.0` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 58 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 69 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 97 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 108 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def tenor_months(text)`（第 119 行）
- 函式 `def rate_of(cells)`（第 141 行）
- 函式 `def read_rates(html, match)`（第 149 行）
- 函式 `def main()`（第 165 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/deposit_rate_compare.py --sources <值> --tenors <值>
```
