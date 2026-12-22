# 客戶主檔 (Vendor/Customer Master) 模糊去重

- **檔案路徑**：`store/database/master_fuzzy_dedupe.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：161 行 · 7432 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
找出資料庫內相似名稱與電話嘅重複供應商或客戶。

> **程式碼內註解（Docstring）**：
> 客戶主檔 Vendor/Customer Master 模糊去重 (covers py2_db_06)
> 
> Input : --db SQLite file (read-only) and --table, or --file Excel/CSV.
>         --id-col, --name-col, --phone-col (optional), --threshold similarity
>         0-100 (default 88).
>         Names are compared after removing case, punctuation and legal-form words
>         (Limited, Ltd, Co, Company, Holdings, HK, 有限公司, 公司 ...), and letters
>         like "A.B.C." are joined to "ABC". Phones are compared on the last 8 digits.
> Output: Excel (--out) with
>           "Pairs"   record A, record B, name similarity, same phone, reason
>                     (SAME NAME / SIMILAR NAME / SAME PHONE)
>           "Groups"  records linked together into duplicate groups, with the
>                     lowest ID suggested as the one to keep
>         Nothing in the database is changed; merging is your decision.
> 
> Example
>     python master_fuzzy_dedupe.py --db fake_accounts.db --table customers --id-col customer_id --name-col name --phone-col phone
>     python master_fuzzy_dedupe.py --file vendor_master.xlsx --id-col "Vendor No" --name-col "Vendor Name" --threshold 92
> 
> Dependencies: sqlite3, difflib, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --id-col 填嘅欄名） | 必填 | `--id-col` |
| （你用 --name-col 填嘅欄名） | 必填 | `--name-col` |
| （你用 --phone-col 填嘅欄名） | 可選 | `--phone-col` |

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定，欄位同上

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--file` | `-` | - |
| `--id-col` | `-` | - |
| `--name-col` | `-` | - |
| `--phone-col` | `-` | - |
| `--threshold` | `88` | - |
| `--out` | `master_duplicates.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 70 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def norm(name)`（第 81 行）
- 函式 `def digits(p)`（第 90 行）
- 函式 `def main()`（第 95 行）

## 執行方式
```powershell
python store/database/master_fuzzy_dedupe.py --db <值> --table <值>
```
