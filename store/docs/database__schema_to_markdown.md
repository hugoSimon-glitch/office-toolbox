# 資料庫結構 (Schema) 自動產生中文 MD

- **檔案路徑**：`store/database/schema_to_markdown.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：93 行 · 4362 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描 `.db` 所有資料表、欄位與索引並寫成說明文件。

> **程式碼內註解（Docstring）**：
> Write a Chinese (zh-hk) Markdown data dictionary for a SQLite database (covers py_db_07).
> 
> Scans every table and view and writes:
>   * 概覽: database file, size, date, table list with row counts
>   * per table: columns (name, type, NOT NULL, default, primary key),
>     foreign keys, indexes (unique or not, columns), row count,
>     3 sample values per column (--no-samples to leave out, e.g. for
>     personal data), and an empty "說明" column for you to fill in
>   * views with their SQL
> Output: <db name>_schema.md (UTF-8). Open in VS Code / Typora / Obsidian,
>         or paste into Confluence / Notion.
> 
> Example
>     python schema_to_markdown.py --db finance.db
>     python schema_to_markdown.py --db finance.db --no-samples --out docs/finance_schema.md
> 
> Dependencies: sqlite3 (standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--out` | `-` | - |
| `--no-samples` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 27 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def q(con, sql, args)`（第 32 行）
- 函式 `def esc(v, n)`（第 36 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/database/schema_to_markdown.py --db <值> --out <值>
```
