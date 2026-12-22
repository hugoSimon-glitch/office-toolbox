# 公開假期 / 交易日曆自動同步 CSV

- **檔案路徑**：`store/web/hk_holidays_calendar.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：127 行 · 6179 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取香港政府公眾假期 1823 iCal/JSON 轉成標準工作日曆。

> **程式碼內註解（Docstring）**：
> 公開假期 / 交易日曆自動同步 CSV (covers py2_scr_09)
> 
> Reads the Hong Kong general holidays published by the government (1823) as
> open data on data.gov.hk, and builds a working-day calendar.
>   Source (checked 2026-12-19): https://www.1823.gov.hk/common/ical/en.json
>   Chinese names: https://www.1823.gov.hk/common/ical/tc.json  (use --lang tc)
>   The JSON covers the current year, the year before and the year after.
> 
> Input : nothing (downloads the official JSON), or --file a saved copy of it.
>         --year (default: every year in the file); --saturday-working if
>         Saturdays are working days for you; --extra-holidays a CSV of company
>         days off (Date, Name) to add.
> Output: in --out-dir (default "hk_calendar"):
>           hk_holidays_<years>.csv     Date, Weekday, Holiday name
>           hk_workdays_<years>.csv     every date: Weekday, Is Holiday, Is Working Day,
>                                       Working Day No. in month
>           hk_workdays_per_month.csv   working days per month
>         Files are UTF-8 with BOM so Excel shows Chinese correctly.
> 
> Example
>     python hk_holidays_calendar.py --year 2027
>     python hk_holidays_calendar.py --lang tc --saturday-working --extra-holidays company_days.csv
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，可選）
- 留空就自動下載；或者已儲存嘅 JSON

**2. 第一張工作表（名稱任意）**（參數 `--extra-holidays`，可選）
- 只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | - |
| Name | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `days.to_csv()` 輸出報表或檔案
- `h.to_csv()` 輸出報表或檔案
- `per.to_csv()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `json`, `pathlib`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--lang` | `en` | - |
| `--file` | `-` | saved copy of the 1823 JSON |
| `--year` | `-` | - |
| `--saturday-working` | `-` | - |
| `--extra-holidays` | `-` | CSV with Date, Name |
| `--out-dir` | `hk_calendar` | - |

## 程式結構
- 函式 `def allowed(url)`（第 38 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 55 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def holidays_from(data)`（第 70 行）
- 函式 `def main()`（第 82 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/hk_holidays_calendar.py --lang <值> --file <值>
```
