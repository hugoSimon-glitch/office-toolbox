# Excel 批量加上/更新自動欄寬與凍結標題

- **檔案路徑**：`store/excel/excel_autofit_freeze.py`
- **分類**：📊 Excel / 對數
- **規模**：136 行 · 5361 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一次過幫資料夾入面所有報表自動調好欄寬唔會出現 `###`。

> **程式碼內註解（Docstring）**：
> Excel 批量加上/更新自動欄寬與凍結標題 (covers py2_xl_01)
> 
> Input : --folder of .xlsx files (or --file one file). For every sheet:
>           * column width fitted to the longest shown value (numbers measured
>             with their number format, e.g. 1,234,567.89), so no "#####"
>           * the header row frozen: the first row that has text in most of its
>             used cells (within the first 10 rows), or --header-row N
>           * header row bold, AutoFilter on the header (--no-filter to skip)
>         --max-width caps very long text columns (default 60).
> Output: copies in --out-dir (default "formatted"); with --inplace the files are
>         changed where they are after a .bak copy is made. Files with macros
>         (.xlsm) are skipped: open those in Excel instead.
>         Note: openpyxl keeps cell values, formats and formulas, but charts and
>         pictures in the file may be lost, so files with charts are skipped
>         unless you add --force.
> 
> Example
>     python excel_autofit_freeze.py --folder month_end_reports
>     python excel_autofit_freeze.py --file tb.xlsx --header-row 3 --inplace
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 複製 / 歸檔檔案

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾，工作表名同欄位不限

**2. 全部工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）
- 任何工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `shutil.copy2()` 複製檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `shutil`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--header-row` | `-` | - |
| `--max-width` | `60` | - |
| `--no-filter` | `-` | - |
| `--inplace` | `-` | - |
| `--force` | `-` | also process files with charts or pictures |
| `--out-dir` | `formatted` | - |

## 程式結構
- 函式 `def shown(v, fmt)`（第 35 行）
- 函式 `def width_of(s)`（第 54 行）
- 函式 `def header_row(ws)`（第 58 行）
- 函式 `def has_drawings(path)`（第 68 行）
- 函式 `def process(path, dest, a)`（第 73 行）
- 函式 `def main()`（第 98 行）

## 執行方式
```powershell
python store/excel/excel_autofit_freeze.py --folder <值> --file <值>
```
