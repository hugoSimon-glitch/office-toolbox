# Excel 名單批量套印 Word 信件/通知書

- **檔案路徑**：`store/word/mail_merge_letters.py`
- **分類**：📝 Word / 文件
- **規模**：146 行 · 5792 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按 Excel 每一行自動填入 Word 範本佔位符並另存獨立 `.docx`。

> **程式碼內註解（Docstring）**：
> Excel list -> one Word letter / notice per row (covers py_doc_01).
> 
> Template: a normal .docx where you type placeholders {{Column Name}} using the
>           exact header names of your Excel file, e.g.
>               Dear {{Contact}},
>               Our records show HK${{Balance}} due from {{Company}} at {{As At}}.
>           Placeholders work in paragraphs, tables, headers and footers, and
>           keep the formatting of the text around them (bold, font...).
> Data    : Excel/CSV, row 1 = headers. Numbers are written with 2 decimals
>           and thousands separators (--raw-numbers to switch off); dates as
>           d Month yyyy (--date-format to change).
> Output  : <out-dir>/<NNN>_<value of --name-col>.docx  (+ a merge_log.csv)
>           Rows with "N" in a column called "Send" are skipped.
>           Any placeholder left in a letter (typo in the header) is reported.
> 
> Example
>     python mail_merge_letters.py --template reminder.docx --data customers.xlsx --name-col Company
>     python mail_merge_letters.py --template notice.docx --data staff.csv --date-format "%d/%m/%Y"
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--data`，必須）
- 每列一封信；欄名要同範本 {{欄名}} 一樣

**2. 唔係工作表**（參數 `--template`，必須）
- Word 範本，用 {{欄名}} 做變數

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | - |
| `--data` | `-` | - |
| `--sheet` | `-` | - |
| `--name-col` | `-` | column used in the file name |
| `--out-dir` | `letters` | - |
| `--date-format` | `%d %B %Y` | - |
| `--raw-numbers` | `-` | - |

## 程式結構
- 函式 `def replace_in_paragraph(p, mapping)`（第 36 行）
- 函式 `def iter_paragraphs(container)`（第 66 行）
- 函式 `def all_paragraphs(doc)`（第 75 行）
- 函式 `def fill(doc, mapping)`（第 83 行）
- 函式 `def fmt(v, date_fmt, raw)`（第 91 行）
- 函式 `def main()`（第 103 行）

## 執行方式
```powershell
python store/word/mail_merge_letters.py --template <值> --data <值>
```
