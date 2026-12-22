# Excel 欄位對照規則匯入 DB 自動清洗

- **檔案路徑**：`store/database/mapping_rules_import.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：146 行 · 7043 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按 JSON 對應表將唔同格式 CSV 統一寫入同一主表。

> **程式碼內註解（Docstring）**：
> Excel 欄位對照規則匯入 DB 自動清洗 (covers py2_db_10)
> 
> Loads CSV / Excel files that come in different layouts (e.g. statements from
> different banks) into ONE table, using a JSON mapping file you keep.
> 
> Input : --rules mapping JSON, for example
>           {
>             "table": "bank_txn",
>             "key": ["account", "txn_date", "amount", "description"],
>             "columns": {"txn_date": "date", "description": "text", "amount": "money",
>                         "account": "text", "source": "text"},
>             "sources": [
>               {"match": "hsbc_*.csv", "map": {"Date": "txn_date", "Transaction Details": "description",
>                                              "Amount": "amount"},
>                "date_format": "%d/%m/%Y", "constants": {"account": "HSBC 001", "source": "HSBC"}},
>               {"match": "boc_*.xlsx", "map": {"交易日期": "txn_date", "摘要": "description",
>                                              "存入": "+amount", "支出": "-amount"},
>                "constants": {"account": "BOC 012", "source": "BOC"}}
>             ]
>           }
>         "+col" / "-col" add / subtract a source column into one target column
>         (for separate deposit and withdrawal columns). Types: text, date (stored
>         YYYY-MM-DD), money (2 decimals, commas, brackets and "CR/DR" handled),
>         number, integer.
>         --folder holds the files; --db the SQLite file.
> Output: rows inserted into the table (created if missing, with a UNIQUE key so a
>         re-run never doubles rows), plus import_log.csv: file, rule, rows read,
>         inserted, duplicates skipped, rows rejected and why.
> 
> Example
>     python mapping_rules_import.py --rules bank_rules.json --folder statements --db finance.db
>     python mapping_rules_import.py --rules rules.json --folder in --db finance.db --dry-run
> 
> Dependencies: sqlite3, pandas, json (openpyxl to read Excel files)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--rules`，必須）
- JSON 對照規則檔，列明每種檔案嘅「來源欄名 → 資料庫欄名」

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- Excel / CSV 資料夾；欄名由規則檔嘅 map 決定

**3. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `fnmatch`, `json`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rules` | `-` | - |
| `--folder` | `-` | - |
| `--db` | `-` | - |
| `--dry-run` | `-` | - |
| `--log` | `import_log.csv` | - |

## 程式結構
- 函式 `def money(v)`（第 50 行）
- 函式 `def clean(v, typ, date_format)`（第 63 行）
- 函式 `def read_any(p)`（第 78 行）
- 函式 `def main()`（第 84 行）

## 執行方式
```powershell
python store/database/mapping_rules_import.py --rules <值> --folder <值>
```
