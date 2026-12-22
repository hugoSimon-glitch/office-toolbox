# Excel 多層表頭 (Multi-header) 攤平工具

- **檔案路徑**：`store/excel/flatten_multiheader.py`
- **分類**：📊 Excel / 對數
- **規模**：145 行 · 6827 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將合併兩行標題嘅系統報表還原成標準資料庫單行欄位。

> **程式碼內註解（Docstring）**：
> Excel 多層表頭 Multi-header 攤平工具 (covers py2_xl_07)
> 
> Turns a system report whose headings take two or more rows (often with merged
> cells, e.g. "2026" over "Jan | Feb | Mar") into one heading row per column,
> ready for pivot tables, Power Query or a database.
> 
> Input : --input Excel/CSV, --sheet (default first), --header-rows N (default 2),
>         --skip-rows M (title lines above the headings, default 0),
>         --sep " - " (joins the heading levels: "2026 - Jan"),
>         --fill-down "Region,Branch" (label columns that are filled only on the
>         first line of each group), --drop-total drops rows whose first cell
>         contains "Total" / "合計" / "小計".
> Output: <name>_flat.xlsx with one header row. Headings missing under a merged
>         cell are filled from the left; repeated names get " (2)", " (3)".
>         Fully empty rows and columns are removed.
> 
> Example
>     python flatten_multiheader.py --input sales_by_month.xlsx --header-rows 2
>     python flatten_multiheader.py --input erp_report.xlsx --skip-rows 3 --header-rows 3 --fill-down "Company,Department" --drop-total
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 多層標題報表，欄位不限；標題有幾多列用 --header-rows 填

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
| `--sheet` | `-` | - |
| `--header-rows` | `2` | - |
| `--skip-rows` | `0` | - |
| `--sep` | ` - ` | - |
| `--fill-down` | `-` | - |
| `--drop-total` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/flatten_multiheader.py --input <值> --sheet <值>
```
