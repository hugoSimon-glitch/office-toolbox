# 股票收市價與股息歷史抓取

- **檔案路徑**：`store/web/stock_price_history.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：139 行 · 6313 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量收集指定股票代號嘅歷史價格與派息紀錄。

> **程式碼內註解（Docstring）**：
> Collect closing prices and dividend history for a list of stock codes (covers py_scr_04).
> 
> Data source: any public CSV or JSON download URL that takes the stock code
> in the address. You give the address pattern with {symbol} in it:
>     --price-url "https://<data provider>/download?symbol={symbol}&interval=d"
>     --div-url   "https://<data provider>/dividends?symbol={symbol}"   (optional)
> The script works out the columns itself (Date + Close / Adj Close, and
> Date + Dividend / Amount) from CSV or from a JSON list of records.
> Pick a provider whose terms allow this use (many free sites do not allow
> automated downloads or redistribution) - no provider is hard-coded.
> Codes: --symbols "0005.HK,0700.HK,2800.HK" or --symbols-file codes.txt
> Output: stock_prices.xlsx
>           "Close"      one column per code, one row per date
>           "Dividends"  code, ex-date, amount
>           "Summary"    last close, change vs --since date, dividends in period,
>                        simple dividend yield (dividends in last 12 months / last close)
> 
> Example
>     python stock_price_history.py --symbols "0005.HK,0700.HK" --price-url "https://<provider>/{symbol}.csv" --since 2026-01-01
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--symbols-file`，同其他來源揀一樣）
- 文字檔，每行一個股票代號；或者用 --symbols

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--symbols` | `-` | - |
| `--symbols-file` | `-` | - |
| `--price-url` | `-` | address with {symbol} |
| `--div-url` | `-` | address with {symbol} (optional) |
| `--since` | `-` | - |
| `--pause` | `2.0` | seconds between requests |
| `--out` | `stock_prices.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 39 行）
- 函式 `def load(url)`（第 49 行）
- 函式 `def find_col(df, names)`（第 66 行）
- 函式 `def main()`（第 77 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/stock_price_history.py --symbols <值> --symbols-file <值>
```
