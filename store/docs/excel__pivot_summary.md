# 多維度樞紐匯總 (Pivot Summary Generator)

- **檔案路徑**：`store/excel/pivot_summary.py`
- **分類**：📊 Excel / 對數
- **規模**：110 行 · 4866 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵產生按月份 x 類別交叉總表並附上小計。

> **程式碼內註解（Docstring）**：
> Month x category summary table with subtotals and grand totals (covers py_xl_08).
> 
> Input : transaction list (Excel/CSV) with a date, one or two category
>         columns and an amount.
> Output: Excel
>           "Pivot"   rows = category (and sub-category with subtotals),
>                     columns = months (yyyy-mm) [or quarters], Total column,
>                     grand total row; subtotal rows bold
>           "Data"    the cleaned rows used
> Options
>     --rows "Department"            one level
>     --rows "Department,Account"    two levels -> subtotal per Department
>     --period month|quarter|year
>     --agg sum|count|mean
> 
> Example
>     python pivot_summary.py --input gl_2026.xlsx --date-col Date --rows "Cost Centre" --value-col Amount
>     python pivot_summary.py --input sales.csv --rows "Region,Product" --period quarter
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- --rows 填 1 至 2 個分類欄

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--value-col` |
| （你用 --rows 填嘅欄名） | 必填 | `--rows` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--date-col` | `Date` | - |
| `--rows` | `-` | 1 or 2 columns, comma separated |
| `--value-col` | `Amount` | - |
| `--period` | `month` | - |
| `--agg` | `sum` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Pivot_Summary.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def main()`（第 39 行）

## 執行方式
```powershell
python store/excel/pivot_summary.py --input <值> --sheet <值>
```
