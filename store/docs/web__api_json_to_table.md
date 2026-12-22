# 公開 API JSON 數據定期抓取消化

- **檔案路徑**：`store/web/api_json_to_table.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：129 行 · 5075 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
呼叫公開 JSON API 並攤平欄位匯出為結構化 CSV/Excel。

> **程式碼內註解（Docstring）**：
> Call a public JSON API, flatten the records and save as CSV / Excel (covers py_scr_10).
> 
>     python api_json_to_table.py --url "https://<api>/v1/rates" --records "result.records" --out rates.xlsx
>     python api_json_to_table.py --url "https://<api>/items" --param "limit=100" --page-param page --max-pages 20
>     python api_json_to_table.py --url "https://<api>/items" --param "pagesize=100" --offset-param offset --page-size 100
> 
> * --records: dotted path to the list of records inside the JSON
>   (e.g. "data", "result.records"); omitted -> the first list found
> * nested fields are flattened: {"a": {"b": 1}} -> column "a.b";
>   lists of values are joined with "; "
> * paging: --page-param (1, 2, 3 ...) or --offset-param (0, size, 2*size ...);
>   stops when a page returns no records or --max-pages is reached
> * --header "X-Api-Key: ..." for APIs that need a free key you were given
>   (keep keys out of shared scripts - pass them on the command line or set
>   the API_KEY environment variable and use --header-env)
> * --append adds the rows to an existing CSV with a "_fetched_at" column, so
>   a scheduled run builds up a history
> Use only APIs whose terms allow this; respect their rate limits (--pause).
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填 API 網址

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_csv()` 輸出報表或檔案
- `df.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--param` | `-` | name=value query parameter |
| `--header` | `-` | "Name: value" |
| `--header-env` | `-` | "Name:ENV_VAR" - header value read from an environment variable |
| `--records` | `-` | dotted path to the record list |
| `--page-param` | `-` | - |
| `--offset-param` | `-` | - |
| `--page-size` | `100` | - |
| `--max-pages` | `1` | - |
| `--pause` | `1.0` | - |
| `--append` | `-` | - |
| `--out` | `api_data.csv` | - |

## 程式結構
- 函式 `def dig(obj, path)`（第 36 行）
- 函式 `def flatten(records)`（第 54 行）
- 函式 `def main()`（第 62 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/api_json_to_table.py --url <值> --param <值>
```
