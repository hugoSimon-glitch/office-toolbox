# Excel 多工作表一鍵合併成單一總表

- **檔案路徑**：`store/excel/merge_sheets.py`
- **分類**：📊 Excel / 對數
- **規模**：104 行 · 4415 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動合併同一活頁簿內所有 Sheet 並附上 `_SheetName` 欄。

> **程式碼內註解（Docstring）**：
> Merge every sheet of a workbook into one table with a _SheetName column (covers py_xl_02).
> 
> Input : one .xlsx (all sheets), or --folder to merge the first sheet (or all
>         sheets with --all-sheets) of every Excel/CSV file in a folder.
>         Columns are lined up by header name (case / spaces ignored); a sheet
>         missing a column gets blanks. Sheets whose names match --skip
>         (regex) are left out, e.g. --skip "Summary|TOC".
> Output: one .xlsx "Merged" (+ "Sources" with row counts per sheet/file).
> 
> Example
>     python merge_sheets.py --input branches.xlsx --out merged.xlsx
>     python merge_sheets.py --folder monthly_reports --all-sheets --skip "Cover|Notes"
>     python merge_sheets.py --input data.xlsx --header-row 3     (headers on row 3)
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 每張工作表都會合併，欄名一樣先會排埋同一欄；標題列用 --header-row 改

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，同其他來源揀一樣）
- Excel / CSV 資料夾；讀全部工作表要加 --all-sheets

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `merged.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | workbook to merge |
| `--folder` | `-` | merge files in this folder instead |
| `--all-sheets` | `-` | with --folder: every sheet, not just the first |
| `--skip` | `-` | regex of sheet names to skip |
| `--header-row` | `1` | - |
| `--out` | `Merged.xlsx` | - |

## 程式結構
- 函式 `def norm(c)`（第 28 行）
- 函式 `def main()`（第 32 行）

## 執行方式
```powershell
python store/excel/merge_sheets.py --input <值> --folder <值>
```
