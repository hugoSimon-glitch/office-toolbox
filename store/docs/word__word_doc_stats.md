# Word 文件字數、標題結構與圖片統計

- **檔案路徑**：`store/word/word_doc_stats.py`
- **分類**：📝 Word / 文件
- **規模**：110 行 · 4340 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查多份報告嘅頁內結構、字數與表格數量並輸出摘要。

> **程式碼內註解（Docstring）**：
> Word report statistics: words, headings, tables, pictures (covers py_doc_09).
> 
> For each .docx (one file or a folder) reports:
>   * English words and Chinese characters (counted separately - Word counts
>     each Chinese character as a word, so "Word count" = both added)
>   * paragraphs, empty paragraphs, headings by level (Heading 1/2/3 or
>     "標題 1"...), tables (+ total rows), pictures, sections, comments
>   * longest paragraph (words) - handy to spot walls of text
>   * an outline of the headings (sheet "Outline")
> Page count is not available without Word itself.
> Output: Doc_Stats.xlsx (or --csv) + a short table on screen.
> 
> Example
>     python word_doc_stats.py --folder "Board pack Dec 2026"
>     python word_doc_stats.py --input report.docx
> 
> Dependencies: python-docx (pandas only for the Excel output)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--out` | `Doc_Stats.xlsx` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def heading_level(p)`（第 31 行）
- 函式 `def stats(path)`（第 41 行）
- 函式 `def main()`（第 77 行）

## 執行方式
```powershell
python store/word/word_doc_stats.py --input <值> --folder <值>
```
