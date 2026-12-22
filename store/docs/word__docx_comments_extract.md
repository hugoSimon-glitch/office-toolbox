# Word 註解 (Comments) 抽取出 Excel 追蹤表

- **檔案路徑**：`store/word/docx_comments_extract.py`
- **分類**：📝 Word / 文件
- **規模**：165 行 · 7384 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
直接解析 `.docx` XML 提取所有審閱註解與作者時間。

> **程式碼內註解（Docstring）**：
> Word 註解 Comments 抽取出 Excel 追蹤表 (covers py2_doc_06)
> 
> Reads the .docx XML directly (no Word needed).
> 
> Input : --file one .docx or --folder of .docx files.
> Output: Excel (--out, default "comments_tracker.xlsx") with
>           "Comments" file, comment no., author, initials, date/time, the text the
>                      comment is attached to, comment text, reply-to (for replies),
>                      Done (resolved in Word 2013+), and blank "Response" and
>                      "Status" columns for you to fill in
>           "By author" number of comments and open comments per author
>         Date/time is shown as Word stores it (usually UTC).
> 
> Example
>     python docx_comments_extract.py --file audit_report_v3.docx
>     python docx_comments_extract.py --folder review_round2 --out round2_comments.xlsx
> 
> Dependencies: zipfile (standard library), lxml, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--out` | `comments_tracker.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 28 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 56 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 67 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def text_of(el)`（第 80 行）
- 函式 `def anchored_text(doc_root)`（第 87 行） — comment id -> document text between commentRangeStart and commentRangeEnd
- 函式 `def extract(path)`（第 103 行）
- 函式 `def main()`（第 135 行）

## 執行方式
```powershell
python store/word/docx_comments_extract.py --file <值> --folder <值>
```
