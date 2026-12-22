# 自動產生月度趨勢圖並嵌入 Excel

- **檔案路徑**：`store/excel/monthly_trend_chart.py`
- **分類**：📊 Excel / 對數
- **規模**：114 行 · 4576 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
於報表工作表直接插入折線圖/柱狀圖（免人手畫圖）。

> **程式碼內註解（Docstring）**：
> Add native Excel line / column charts of monthly trends (covers py_xl_10).
> 
> The charts are real Excel charts (not pictures), so they update if you
> change the numbers later.
> 
> Input : a workbook with a table: first column = month / label, other
>         columns = series (e.g. Revenue, Cost, Profit), header in row 1.
>         Or --from-transactions: a transaction list (Date, Amount[, Category])
>         is first summed by month into a new sheet "Monthly".
> Output: same workbook saved as <name>_charts.xlsx with
>           - a line chart of all series
>           - a clustered column chart of all series
>         placed to the right of the table (or on sheet --chart-sheet).
> 
> Example
>     python monthly_trend_chart.py --input kpi.xlsx --sheet KPI
>     python monthly_trend_chart.py --input gl.xlsx --from-transactions --date-col Date --value-col Amount --cat-col Type
> 
> Dependencies: openpyxl (pandas only for --from-transactions)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 第一欄係月份／標籤，其他欄係系列；第 1 列標題

**2. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 用 --from-transactions（交易明細）先係呢個格式

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--value-col` |
| （你用 --cat-col 填嘅欄名） | 可選 | `--cat-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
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
| `--sheet` | `-` | - |
| `--from-transactions` | `-` | - |
| `--date-col` | `Date` | - |
| `--value-col` | `Amount` | - |
| `--cat-col` | `-` | - |
| `--title` | `Monthly trend` | - |
| `--chart-sheet` | `-` | put charts on this (new) sheet |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 31 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def build_monthly(path, sheet, date_col, value_col, cat_col)`（第 36 行）
- 函式 `def main()`（第 57 行）

## 執行方式
```powershell
python store/excel/monthly_trend_chart.py --input <值> --sheet <值>
```
