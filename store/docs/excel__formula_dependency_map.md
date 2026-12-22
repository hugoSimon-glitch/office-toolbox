# Excel 跨工作表公式依賴關係清單

- **檔案路徑**：`store/excel/formula_dependency_map.py`
- **分類**：📊 Excel / 對數
- **規模**：168 行 · 8492 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描所有儲存格公式，列出邊啲表參照緊其他表或外部檔。

> **程式碼內註解（Docstring）**：
> Excel 跨工作表公式依賴關係清單 (covers py2_xl_02)
> 
> Input : --file workbook.xlsx (or .xlsm; macros are not run or changed).
> Output: Excel (--out, default "<name>_dependencies.xlsx") with
>           "Formulas"  every formula that points outside its own sheet: sheet,
>                       cell, formula, sheets it reads, external file it reads
>           "Sheet map" from-sheet x to-sheet: number of formulas linking them
>           "External"  external workbooks referenced ([1], [2] ... resolved to
>                       file names) and how many formulas use each
>           "Names"     defined names and what they point to
>           "Summary"   formula count per sheet, cross-sheet and external counts,
>                       #REF! formulas
>         Read-only: the workbook is not changed.
> 
> Example
>     python formula_dependency_map.py --file group_consol.xlsx
>     python formula_dependency_map.py --file budget.xlsm --out budget_links.xlsx
> 
> Dependencies: openpyxl, re (pandas to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何有公式嘅 Excel

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 32 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 37 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 65 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 76 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def external_files(path)`（第 88 行）
- 函式 `def main()`（第 106 行）

## 執行方式
```powershell
python store/excel/formula_dependency_map.py --file <值> --out <值>
```
