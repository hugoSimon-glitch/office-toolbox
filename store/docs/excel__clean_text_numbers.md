# 批量清理空格、全形字元與文字數字

- **檔案路徑**：`store/excel/clean_text_numbers.py`
- **分類**：📊 Excel / 對數
- **規模**：107 行 · 4438 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
移除不可見空白、`Chr(160)` 及將文字數字轉回 float。

> **程式碼內註解（Docstring）**：
> Clean messy exported data: spaces, CHAR(160), full-width characters, text numbers (covers py_xl_05).
> 
> For every text cell (all sheets, or --sheets):
>   * removes non-breaking spaces (CHAR(160)), zero-width spaces, tabs, line
>     breaks, leading / trailing spaces, and squeezes double spaces
>   * converts full-width characters to normal ones: ＡＢＣ１２３，．（） -> ABC123,.()
>     (Chinese characters are not touched)
> For columns you list in --num-cols (or every column with --all-numeric):
>   * text numbers become real numbers: "1,234.50" -> 1234.5, "(1,234.50)" -> -1234.5,
>     "1,234.50-" -> -1234.5, "HK$1,234" -> 1234, "12%" -> 0.12
>   * text that keeps a leading zero (e.g. account 00123) is left as text
> Writes <name>_clean.xlsx and prints what was changed per sheet.
> Formulas are not touched.
> 
> Example
>     python clean_text_numbers.py --input erp_export.xlsx --num-cols "Amount,Debit,Credit"
>     python clean_text_numbers.py --input dump.xlsx --all-numeric
> 
> Dependencies: pandas, openpyxl  (openpyxl edits the cells in place so formats stay)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 任何工作表；可以用 --sheets 揀；要轉數字嘅欄名用 --num-cols 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `unicodedata`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheets` | `-` | - |
| `--header-row` | `1` | - |
| `--num-cols` | `-` | headers of columns to convert to numbers |
| `--all-numeric` | `-` | try every column |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 34 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def clean_text(s)`（第 39 行）
- 函式 `def to_number(s)`（第 47 行）
- 函式 `def main()`（第 64 行）

## 執行方式
```powershell
python store/excel/clean_text_numbers.py --input <值> --sheets <值>
```
