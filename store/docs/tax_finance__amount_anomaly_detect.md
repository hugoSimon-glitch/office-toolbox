# 資料表異常數值偵測 (Z-Score / IQR)

- **檔案路徑**：`store/tax_finance/amount_anomaly_detect.py`
- **分類**：💰 稅務 / 財務
- **規模**：131 行 · 6517 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料庫交易金額，標記統計上極端異常嘅紀錄。

> **程式碼內註解（Docstring）**：
> 資料表異常數值偵測 Z-Score / IQR (covers py2_db_05)
> 
> Input : --db SQLite file (read-only) and either --table with --amount-col, or
>         --query "SELECT ..." for your own selection.
>         --group-col compares each amount only with others in its group
>         (e.g. account or supplier), which finds "big for this supplier".
>         --method zscore (|z| > --z, default 3) or iqr (outside Q1 - k*IQR ..
>         Q3 + k*IQR, k = --k default 1.5) or both.
>         Groups with fewer than --min-group rows are skipped (too few to judge).
> Output: Excel (--out) with
>           "Outliers" flagged rows with the group's mean, median, z-score, IQR limits
>           "Groups"   statistics per group and number of outliers
>           "All"      every row with its scores (for filtering yourself)
> 
> Example
>     python amount_anomaly_detect.py --db ledger.db --table payments --amount-col amount --group-col method
>     python amount_anomaly_detect.py --db ledger.db --query "SELECT * FROM invoices WHERE invoice_date >= '2026-07-01'" --amount-col total --method iqr
> 
> Dependencies: sqlite3, pandas, numpy (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫；資料表用 --table 指定，要有 --amount-col 填嘅金額欄（可加 --group-col 分組欄）

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `numpy` — 數值運算與陣列計算
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--query` | `-` | - |
| `--amount-col` | `-` | - |
| `--group-col` | `-` | - |
| `--method` | `both` | - |
| `--z` | `3.0` | - |
| `--k` | `1.5` | - |
| `--min-group` | `8` | - |
| `--out` | `anomalies.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 29 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 57 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 68 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 77 行）

## 執行方式
```powershell
python store/tax_finance/amount_anomaly_detect.py --db <值> --table <值>
```
