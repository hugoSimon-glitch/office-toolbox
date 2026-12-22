# 自動套用會計專業排版與條件格式

- **檔案路徑**：`store/excel/format_accounting.py`
- **分類**：📊 Excel / 對數
- **規模**：106 行 · 4545 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統一字體、凍結標題、千分位格式、自動欄寬及負數紅字。

> **程式碼內註解（Docstring）**：
> Apply a standard accounting layout to every sheet of a workbook (covers py_xl_03).
> 
> For each worksheet (or --sheets A,B):
>   * one font for the whole sheet (FONT_NAME / FONT_SIZE)
>   * header row bold, light grey fill, bottom border, wrap text, frozen
>   * numeric cells: #,##0.00 with negatives in red brackets, e.g. (1,234.00)
>     (cells already formatted as % or dates are left alone)
>   * date cells: yyyy-mm-dd
>   * conditional format: any negative number in the used range shown red
>   * column widths fitted to content (max MAX_WIDTH)
>   * AutoFilter on the header row
> Saves to a new file (<name>_formatted.xlsx) unless --in-place.
> 
> Example
>     python format_accounting.py --input report.xlsx
>     python format_accounting.py --input report.xlsx --header-row 3 --sheets "P&L,BS" --in-place
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 任何工作表；可以用 --sheets 揀

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheets` | `-` | comma separated sheet names (default all) |
| `--header-row` | `1` | - |
| `--in-place` | `-` | - |
| `--no-filter` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 38 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def main()`（第 43 行）

## 執行方式
```powershell
python store/excel/format_accounting.py --input <值> --sheets <值>
```
