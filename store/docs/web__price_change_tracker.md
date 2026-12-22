# 電商 / 供應商商品價格變動追蹤

- **檔案路徑**：`store/web/price_change_tracker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：115 行 · 5355 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較唔同日期抓取嘅價格，列出漲跌幅明細。

> **程式碼內註解（Docstring）**：
> Track product / supplier prices on public web pages and report changes (covers py_scr_05).
> 
> Watch list (watchlist.csv, UTF-8) - one row per item:
>     Item,URL,Selector
>     A4 paper 5 reams,https://<shop>/a4-paper,.product-price
>     Toner HP 26A,https://<supplier>/hp26a,#price
> Selector = CSS selector of the element that shows the price (right-click
> the price in Chrome > Inspect, then Copy > Copy selector). Leave it blank
> to take the first "$123.45"-looking amount on the page.
> Each run:
>   * fetches every URL (robots.txt checked, 3 s pause, no login)
>   * reads the price (HK$ / $ / commas handled)
>   * appends to price_history.csv (date, item, price, url)
>   * prints and saves price_changes_<date>.xlsx: previous price, new price,
>     change, change % - sorted with the biggest moves first
> Use only on sites whose terms allow automated price checks; many shops
> use anti-bot protection, in which case this script will simply fail.
> 
> Example
>     python price_change_tracker.py --watchlist watchlist.csv
> 
> Dependencies: requests, beautifulsoup4, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--watchlist`，必須）
- 只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Item | 必填 | - |
| URL | 必填 | - |
| Selector | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `hist.to_csv()` 輸出報表或檔案
- `rep.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--watchlist` | `watchlist.csv` | - |
| `--history` | `price_history.csv` | - |
| `--pause` | `3.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行）
- 函式 `def read_price(html, selector)`（第 51 行）
- 函式 `def main()`（第 68 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/price_change_tracker.py --watchlist <值> --history <值>
```
