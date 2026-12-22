# CSV 欄位型態與空值品質稽核

- **檔案路徑**：`store/database/data_quality_audit.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：111 行 · 5224 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查資料庫欄位嘅 NULL 比例、唯一值數與異常極值。

> **程式碼內註解（Docstring）**：
> Column-by-column data quality audit of a CSV / Excel file or SQLite table (covers py_db_05).
> 
> For each column:
>   * inferred type (number / date / text / mixed), % numbers, % dates
>   * NULL / blank count and %, distinct values, duplicate values
>   * min, max, mean, median for numbers; earliest / latest for dates
>   * outliers: values outside Q1 - 3*IQR .. Q3 + 3*IQR (count + examples)
>   * values with leading / trailing spaces, text numbers in a number column
>   * top 5 most frequent values
> Flags (column "Check"): HIGH NULLS (>= --null-pct), MIXED TYPES, OUTLIERS,
> SPACES, ALL SAME VALUE, POSSIBLE KEY (all distinct).
> Output: Data_Quality.xlsx with "Columns" (one row per column) and
>         "Outliers" (rows that hit the outlier rule, with row number).
> 
> Example
>     python data_quality_audit.py --input vendor_master.csv
>     python data_quality_audit.py --db finance.db --table gl --null-pct 20
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，同其他來源揀一樣）
- 任何表格，欄位不限

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `res.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--null-pct` | `10.0` | - |
| `--out` | `Data_Quality.xlsx` | - |

## 程式結構
- 函式 `def main()`（第 29 行）

## 執行方式
```powershell
python store/database/data_quality_audit.py --input <值> --sheet <值>
```
