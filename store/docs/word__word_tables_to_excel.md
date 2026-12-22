# Word 內所有表格批量提取轉 Excel

- **檔案路徑**：`store/word/word_tables_to_excel.py`
- **分類**：📝 Word / 文件
- **規模**：124 行 · 4951 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描 `.docx` 所有 Table 並逐個工作表匯出成 Excel。

> **程式碼內註解（Docstring）**：
> Extract every table in Word file(s) to Excel, one sheet per table (covers py_doc_03).
> 
> Input : one .docx, or --folder (every .docx in it)
> Output: <name>_tables.xlsx (one per Word file), or with --one-workbook a
>         single workbook for the whole folder. Sheet names: T01, T02 ...
>         (prefixed by the file name in one-workbook mode). An "Index" sheet
>         lists each table with its size and the paragraph text just before it
>         (usually the table caption / heading).
> Cell values that look like numbers - 1,234.50  (1,234.50)  -5  12% - are
> converted to real numbers (--keep-text to switch off). Merged cells are
> repeated in each cell they cover. Nested tables are flattened to text.
> 
> Example
>     python word_tables_to_excel.py --input audit_report.docx
>     python word_tables_to_excel.py --folder contracts --one-workbook --out all_tables.xlsx
> 
> Dependencies: python-docx, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--one-workbook` | `-` | - |
| `--keep-text` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 37 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def to_value(s, keep_text)`（第 42 行）
- 函式 `def tables_with_captions(doc)`（第 53 行） — Yield (table, text of the paragraph before it) in document order.
- 函式 `def table_to_rows(tbl, keep_text)`（第 65 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/word/word_tables_to_excel.py --input <值> --folder <值>
```
