# SQLite 全文搜尋 (FTS5) 單據索引庫

- **檔案路徑**：`store/invoice_pdf/pdf_fulltext_index.py`
- **分類**：🧾 發票 / PDF
- **規模**：121 行 · 5263 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將大量 PDF 發票文字存入 FTS5，秒級全文搜尋單據內容。

> **程式碼內註解（Docstring）**：
> SQLite 全文搜尋 FTS5 單據索引庫 (covers py2_db_08)
> 
> Two commands:
>   index   read every PDF in --folder (and sub-folders) with pypdf and store the
>           text of each page in an FTS5 table. Re-running only re-reads files that
>           are new or changed (size or modified time), and drops deleted files.
>   search  full-text search: words, "exact phrase", OR, NOT, prefix*  e.g.
>           "ABC Trading" AND invoice   |   provision NOT reversal   |   inv2026*
>           Chinese text is matched by character trigrams, so 2+ character words
>           work (e.g. 發票, 有限公司).
> 
> Input : --db index file (default doc_index.db), --folder of PDFs for "index";
>         a query for "search".
> Output: index: the .db file with tables files and pages_fts; a summary line.
>         search: file, page and a snippet with the hit in [brackets], best first;
>                 --csv saves the results.
> 
> Example
>     python pdf_fulltext_index.py index --folder D:\Invoices\2026
>     python pdf_fulltext_index.py search ""ABC Trading" AND 2026"
>     python pdf_fulltext_index.py search 撥備 --limit 50 --csv hits.csv
> 
> Dependencies: sqlite3 (standard library), pypdf

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 資料夾

**2. 唔係工作表**（參數 `--db`，可選）
- 索引檔，第一次用會自動建立

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--db` | `doc_index.db` | - |
| `query` | `-` | - |
| `--db` | `doc_index.db` | - |
| `--limit` | `20` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def connect(db)`（第 34 行）
- 函式 `def index(a)`（第 43 行）
- 函式 `def search(a)`（第 84 行）
- 函式 `def main()`（第 105 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_fulltext_index.py --folder <值> --db <值>
```
