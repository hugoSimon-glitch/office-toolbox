# 財務摘要自動填入 Word 月結報告

- **檔案路徑**：`store/word/monthly_report_filler.py`
- **分類**：📝 Word / 文件
- **規模**：160 行 · 6232 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 Excel KPI 數字與摘要表自動寫入 Word 管理層報告。

> **程式碼內註解（Docstring）**：
> Fill a Word management report with KPI figures and tables from Excel (covers py_doc_08).
> 
> Excel workbook (--data):
>   * sheet "KPI" with two columns: Name | Value   (e.g. Revenue | 1234567.8)
>     -> each {{Name}} in the Word template is replaced by the value
>        (numbers formatted #,##0 or with --decimals; % for names ending in %)
>   * any other sheet, e.g. "PL_Summary", can be inserted as a Word table by
>     putting a paragraph containing only {{TABLE:PL_Summary}} in the template
> Template (--template): your normal report .docx with the placeholders.
>     {{Period}} and {{Report Date}} are always available.
> Output: filled report .docx (formatting of the template kept), plus a list
>         of placeholders that had no value.
> 
> Example
>     python monthly_report_filler.py --template mgmt_report_tpl.docx --data kpi_dec.xlsx --period "December 2026"
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. KPI**（參數 `--data`，必須）
- 按欄位次序讀，標題文字唔拘；A 欄名稱要同範本 {{名稱}} 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| A 欄 名稱 | 必填 | - |
| B 欄 數值 | 必填 | - |

**2. （其他工作表，名稱自由）**（參數 `--data`，必須）
- 範本寫 {{TABLE:工作表名}} 就會插入成表格

**3. 唔係工作表**（參數 `--template`，必須）
- Word 範本

**唔同名點算**：按欄位次序讀，標題文字唔拘；工作表名要一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `numbers`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | - |
| `--data` | `-` | - |
| `--period` | `-` | - |
| `--decimals` | `0` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 35 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def replace_in_paragraph(p, mapping)`（第 40 行）
- 函式 `def iter_paragraphs(container)`（第 70 行）
- 函式 `def fmt_value(name, v, decimals)`（第 79 行）
- 函式 `def insert_table_after(paragraph, df, decimals)`（第 90 行）
- 函式 `def main()`（第 112 行）

## 執行方式
```powershell
python store/word/monthly_report_filler.py --template <值> --data <值>
```
