# 多網頁 Batch 狀態碼與載入時間檢測

- **檔案路徑**：`store/web/url_health_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：164 行 · 7643 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量檢查常用業務網址是否正常運作及回應秒數。

> **程式碼內註解（Docstring）**：
> 多網頁 Batch 狀態碼與載入時間檢測 (covers py2_scr_10)
> 
> Input : --urls-file a .txt (one URL per line) or Excel/CSV with a "URL" column
>         (optional "Name" column), or --url repeated. Use it for your own business
>         pages and services (company site, online banking login page, e-filing,
>         supplier portals). robots.txt is respected unless you add --own-sites
>         for sites you run yourself. Nothing is submitted and nobody is logged in.
>         --slow seconds above which a page is marked SLOW (default 3).
> Output: Excel (--out) with
>           "Results" Name, URL, Status Code, OK / SLOW / ERROR, seconds, final URL
>                     after redirects, page title, SSL certificate error if any
>           "Summary" count by result
>         Exit code 1 when any page is not OK, so a scheduled task can alert you.
> 
> Example
>     python url_health_check.py --urls-file business_links.xlsx
>     python url_health_check.py --url "https://<your site>/" --url "https://<your site>/contact" --slow 2 --own-sites
> 
> Dependencies: requests, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--urls-file`，同其他來源揀一樣）
- 亦可以用 .txt，每行一個網址

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| URL | 必填 | - |
| Name | 可選 | - |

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
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `concurrent`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--urls-file` | `-` | - |
| `--url` | `-` | - |
| `--slow` | `3.0` | - |
| `--own-sites` | `-` | skip robots.txt for sites you run |
| `--workers` | `4` | - |
| `--out` | `url_health.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 36 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 53 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 64 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 92 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 103 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def check(name, url, own, slow)`（第 112 行）
- 函式 `def main()`（第 132 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/url_health_check.py --urls-file <值> --url <值>
```
