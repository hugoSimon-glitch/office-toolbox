# 自動產生月度工作報告 Word 封面與目錄

- **檔案路徑**：`store/word/monthly_report_cover.py`
- **分類**：📝 Word / 文件
- **規模**：160 行 · 6925 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按月份與部門自動套用標準封面、標題樣式與表格框線。

> **程式碼內註解（Docstring）**：
> 自動產生月度工作報告 Word 封面與目錄 (covers py2_doc_02)
> 
> Input : --company, --title (default "Monthly Management Report"), --month YYYY-MM,
>         --department, --prepared-by, --sections "Overview,Financial Results,..."
>         Optional --data Excel: each sheet becomes a table under the section with
>         the same name (or under "Appendix" when no section matches).
>         Optional --logo image for the cover.
> Output: .docx (--out, default "<department>_<month>_report.docx") with
>           cover page (logo, company, title, department, month in words,
>           prepared by, date, "CONFIDENTIAL"), then a table of contents
>           (press F9 in Word, or right-click > Update Field, to fill page numbers),
>           then each section as Heading 1 with a placeholder paragraph,
>           tables with grid borders, bold header row, numbers right-aligned
>           with thousand separators, page numbers "Page X of Y" in the footer.
> 
> Example
>     python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --prepared-by Hugo
>     python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --sections "Overview,Cash,AR,AP" --data dec_tables.xlsx
> 
> Dependencies: python-docx (pandas and openpyxl only for --data)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--data`，可選）
- 可選；工作表名同章節名一樣就會放入嗰章，否則放附錄

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--company` | `-` | - |
| `--title` | `Monthly Management Report` | - |
| `--month` | `-` | YYYY-MM |
| `--department` | `Finance` | - |
| `--prepared-by` | `-` | - |
| `--sections` | `Executive Summary,Financial Results,Cash Flow,Receivables and Payables,Key Issues,Appendix` | - |
| `--data` | `-` | - |
| `--logo` | `-` | - |
| `--font` | `Arial` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def field(paragraph, instr)`（第 35 行）
- 函式 `def borders(table)`（第 48 行）
- 函式 `def add_df(doc, df)`（第 60 行）
- 函式 `def main()`（第 79 行）

## 執行方式
```powershell
python store/word/monthly_report_cover.py --company <值> --title <值>
```
