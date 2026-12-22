# Word 內所有超連結抽出並驗證有效性

- **檔案路徑**：`store/word/docx_link_checker.py`
- **分類**：📝 Word / 文件
- **規模**：154 行 · 7010 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出報告內所有外部連結並檢查有冇 404 死鏈。

> **程式碼內註解（Docstring）**：
> Word 內所有超連結抽出並驗證有效性 (covers py2_doc_03)
> 
> Input : --file report.docx or --folder of .docx files. --no-check only lists
>         the links. Links are checked with a normal GET request (no login, no
>         cookies); mailto: and internal bookmarks are listed but not checked.
> Output: Excel (--out, default "docx_links.xlsx") with
>           "Links"   file, display text, URL, status code, OK / BROKEN / ERROR /
>                     NOT CHECKED, final URL after redirects, seconds
>           "Summary" count by result per file
>         Links inside headers, footers and footnotes are included.
> 
> Example
>     python docx_link_checker.py --file annual_report.docx
>     python docx_link_checker.py --folder reports --out link_check.xlsx
> 
> Dependencies: requests, lxml (installed with python-docx), pandas and openpyxl to write Excel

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
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `time`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--no-check` | `-` | - |
| `--out` | `docx_links.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 28 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 56 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 67 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def links_in(path)`（第 80 行）
- 函式 `def check(url, cache)`（第 105 行）
- 函式 `def main()`（第 123 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/word/docx_link_checker.py --file <值> --folder <值>
```
