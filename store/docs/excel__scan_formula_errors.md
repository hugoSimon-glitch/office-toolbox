# Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描

- **檔案路徑**：`store/excel/scan_formula_errors.py`
- **分類**：📊 Excel / 對數
- **規模**：99 行 · 4125 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描成個資料夾所有 Excel，列出有公式錯誤嘅位置。

> **程式碼內註解（Docstring）**：
> Scan a folder of Excel files for #REF!, #DIV/0!, #N/A ... (covers py_xl_09).
> 
> How it works: openpyxl reads each workbook twice
>   * with data_only=True  -> the values Excel saved (shows the error results)
>   * normally             -> the formulas (to show what caused the error)
> It also flags formulas that contain "#REF!" in their text (a deleted range),
> even if the cached value looks fine.
> Note: values are the ones saved by Excel at the last save. A file created
> by a script and never opened in Excel has no saved values; those cells show
> as "not calculated" and only the #REF! text check applies.
> 
> Output: Formula_Errors.xlsx with File, Sheet, Cell, Error, Formula and a
>         summary by file and error type. Sub-folders included with --recursive.
> 
> Example
>     python scan_formula_errors.py --folder "Month end 2026-12"
>     python scan_formula_errors.py --folder reports --recursive --out errors.xlsx
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Excel 檔資料夾，工作表名同欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `collections`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--recursive` | `-` | - |
| `--out` | `Formula_Errors.xlsx` | - |

## 程式結構
- 函式 `def scan(path)`（第 33 行）
- 函式 `def main()`（第 60 行）

## 執行方式
```powershell
python store/excel/scan_formula_errors.py --folder <值> --recursive <值>
```
