# PDF 公開報告目錄與關鍵字快速檢索

- **檔案路徑**：`store/web/pdf_report_search.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：193 行 · 8433 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
下載公開報告後即時搜尋特定詞彙（如「稅務」、「撥備」）出現頁數。

> **程式碼內註解（Docstring）**：
> PDF 公開報告目錄與關鍵字快速檢索 (covers py2_scr_07)
> 
> Input : PDFs on your computer (--pdf, repeat or use a wildcard folder with --folder)
>         and/or public PDF links (--url, repeat; robots.txt checked, no login;
>         downloaded copies are kept in --download-dir).
>         --keywords comma list, e.g. "稅務,撥備,provision,impairment"
>         (plain text, case-insensitive; add --regex to use regular expressions)
> Output: Excel (--out) with
>           "Hits"      keyword, file, page number, text around the hit
>           "Summary"   number of hits per keyword per file, pages listed
>           "Contents"  the PDF bookmarks / outline (table of contents) with page numbers
>         Scanned PDFs (pictures with no text layer) show as "no text" in Summary.
> 
> Example
>     python pdf_report_search.py --pdf annual_report.pdf --keywords "稅務,撥備,going concern"
>     python pdf_report_search.py --url "https://<public report>.pdf" --keywords "impairment,ECL"
>     python pdf_report_search.py --folder reports --keywords "provision" --out hits.xlsx
> 
> Dependencies: requests, pypdf (pandas and openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，同其他來源揀一樣）
- PDF 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- PDF 資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `p.write_bytes()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | - |
| `--folder` | `-` | - |
| `--url` | `-` | - |
| `--keywords` | `-` | - |
| `--regex` | `-` | - |
| `--context` | `60` | characters each side of a hit |
| `--download-dir` | `pdf_downloads` | - |
| `--pause` | `1.5` | - |
| `--out` | `pdf_keyword_hits.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 52 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 63 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 91 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 102 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def outline(reader)`（第 111 行）
- 函式 `def main()`（第 132 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/pdf_report_search.py --pdf <值> --folder <值>
```
