# Excel 工作表批量轉獨立 CSV (UTF-8 BOM)

- **檔案路徑**：`store/excel/sheets_to_csv.py`
- **分類**：📊 Excel / 對數
- **規模**：75 行 · 3093 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
確保中文唔亂碼，將每個工作表拆出獨立 `.csv`。

> **程式碼內註解（Docstring）**：
> Excel 工作表批量轉獨立 CSV UTF-8 BOM (covers py2_xl_04)
> 
> Input : --file workbook.xlsx (or --folder of workbooks). Formulas are exported
>         as the values Excel last saved (open and save the file in Excel first
>         if it was made by a program that does not calculate). Hidden sheets are
>         skipped unless --include-hidden.
> Output: one CSV per sheet in --out-dir (default "csv_out"), named
>         <workbook>__<sheet>.csv, UTF-8 with BOM so Excel shows Chinese correctly.
>         Dates are written as YYYY-MM-DD (YYYY-MM-DD HH:MM when they have a time),
>         numbers without thousand separators, empty trailing rows and columns removed.
> 
> Example
>     python sheets_to_csv.py --file tb_dec.xlsx
>     python sheets_to_csv.py --folder exports --out-dir csv --include-hidden
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）
- 任何工作表，欄位不限

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--include-hidden` | `-` | - |
| `--out-dir` | `csv_out` | - |

## 程式結構
- 函式 `def cell_out(v)`（第 28 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/excel/sheets_to_csv.py --file <值> --folder <值>
```
