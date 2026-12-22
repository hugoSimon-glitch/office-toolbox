# Excel 日期時間序列補齊 (填補缺失月份)

- **檔案路徑**：`store/excel/fill_missing_months.py`
- **分類**：📊 Excel / 對數
- **規模**：134 行 · 6875 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動補全斷開嘅日期/月份列並填 0，方便畫連續趨勢圖。

> **程式碼內註解（Docstring）**：
> Excel 日期時間序列補齊 填補缺失月份 (covers py2_xl_09)
> 
> Input : --input Excel/CSV in long format, e.g. Account, Month, Amount.
>         --date-col the date or month column (2026-03, 2026-03-31, Mar-2026 ...)
>         --group-cols columns that identify each series (e.g. "Account,Branch");
>                      leave out for one series
>         --value-cols columns to fill with 0 in the added rows (default: all
>                      numeric columns)
>         --freq M (month, default), Q (quarter), D (day), W (week)
>         --start / --end the range to cover (default: earliest to latest date in
>                      the whole file, so every series covers the same months)
> Output: <name>_filled.xlsx: every series has every period, added rows have the
>         values 0 and "Filled = Yes"; sheet "Wide" has periods as columns (ready
>         for a trend chart); sheet "Added" lists only the rows that were added.
>         Rows with the same group and period are summed first.
> 
> Example
>     python fill_missing_months.py --input expense_by_month.xlsx --date-col Month --group-cols Account
>     python fill_missing_months.py --input sales.csv --date-col Date --group-cols "Shop" --value-cols Sales --start 2026-01 --end 2026-12
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- --group-cols、--value-cols 可以填多欄，用逗號分隔

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --date-col 填嘅欄名） | 必填 | `--date-col` |
| （你用 --group-cols 填嘅欄名） | 可選 | `--group-cols` |
| （你用 --value-cols 填嘅欄名） | 可選 | `--value-cols` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--date-col` | `-` | - |
| `--group-cols` | `-` | - |
| `--value-cols` | `-` | - |
| `--freq` | `M` | - |
| `--start` | `-` | - |
| `--end` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/fill_missing_months.py --input <值> --date-col <值>
```
