# 存貨成本計算器 (FIFO / 加權平均)

- **檔案路徑**：`store/tax_finance/inventory_costing.py`
- **分類**：💰 稅務 / 財務
- **規模**：156 行 · 8092 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取進出貨紀錄自動計出期末存貨成本與銷貨成本 (COGS)。

> **程式碼內註解（Docstring）**：
> 存貨成本計算器 FIFO / 加權平均 (covers py2_acc_02)
> 
> Input : stock movement file (Excel/CSV), one row per movement, columns
>           Date, Item, Type (IN / OUT), Qty, Unit Cost (needed on IN rows only)
>         Column names can be changed with --date-col, --item-col, --type-col,
>         --qty-col, --cost-col. Rows are processed in date order (file order
>         within the same date). An opening balance is an IN row dated first.
> Output: Excel with
>           "Movements" each OUT row costed (COGS) and running balance per item
>           "Closing"   closing qty, closing value, unit cost per item
>           "COGS"      total COGS per item
>           "Layers"    FIFO layers left at the end (FIFO only)
>           "Errors"    OUT rows that took more than the stock on hand
> Methods: fifo (first in, first out) or wavg (perpetual moving weighted average).
> 
> Example
>     python inventory_costing.py --input stock_moves.xlsx --method fifo
>     python inventory_costing.py --input stock_moves.csv --method wavg --out cogs_wavg.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Type＝IN / OUT；Unit Cost 只 IN 列要填

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Item | 必填 | `--item-col` |
| Type | 必填 | `--type-col` |
| Qty | 必填 | `--qty-col` |
| Unit Cost | 必填 | `--cost-col` |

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
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--method` | `fifo` | - |
| `--date-col` | `Date` | - |
| `--item-col` | `Item` | - |
| `--type-col` | `Type` | - |
| `--qty-col` | `Qty` | - |
| `--cost-col` | `Unit Cost` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/tax_finance/inventory_costing.py --input <值> --method <值>
```
