# 單一 Excel 檔案瘦身與格式垃圾清理

- **檔案路徑**：`store/excel/excel_slim_cleanup.py`
- **分類**：📊 Excel / 對數
- **規模**：122 行 · 5312 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
移除尾端過多空白格式列，將幾十 MB 肥大表壓回正常大小。

> **程式碼內註解（Docstring）**：
> 單一 Excel 檔案瘦身與格式垃圾清理 (covers py2_xl_10)
> 
> Big file sizes usually come from formatting that runs to row 1,048,576,
> thousands of unused styles, or leftover conditional formats and data
> validations far below the data. This script finds the real last row and column
> with data on every sheet and removes what lies beyond.
> 
> Input : --file book.xlsx. The original is never changed.
>         Files with charts, pictures, pivot tables or macros are refused, because
>         openpyxl (the library used) does not keep those; open them in Excel and
>         use the VBA "trim used range" module instead. --report only measures.
> Output: <name>_slim.xlsx and a report printed and saved as <name>_slim_report.csv:
>         each sheet's used range before and after, row / column formats removed,
>         conditional formats and validations removed or trimmed, file size before
>         and after.
> 
> Example
>     python excel_slim_cleanup.py --file bloated_tb.xlsx
>     python excel_slim_cleanup.py --file bloated_tb.xlsx --report
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `os`, `pathlib`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--report` | `-` | measure only, do not write a new file |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 36 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def last_data(ws)`（第 41 行）
- 函式 `def main()`（第 50 行）

## 執行方式
```powershell
python store/excel/excel_slim_cleanup.py --file <值> --report <值>
```
