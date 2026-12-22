# 兩份 Excel 欄位結構與數值差異比較

- **檔案路徑**：`store/excel/compare_workbooks.py`
- **分類**：📊 Excel / 對數
- **規模**：135 行 · 5927 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊版本報表，精準標記新增/刪除列與改動儲存格。

> **程式碼內註解（Docstring）**：
> Compare two versions of a report: columns, rows and changed cells (covers py_xl_04).
> 
> Two modes
>   * --key "Invoice"  (recommended): rows are matched by a key column (or
>     several: --key "Entity,Invoice"), so inserted / deleted / re-sorted
>     rows do not cause false differences.
>   * no --key: rows are compared by position (row 1 vs row 1 ...).
> Reports
>   "Summary"       column changes, row counts
>   "Added rows"    rows only in NEW
>   "Deleted rows"  rows only in OLD
>   "Changed cells" key, column, old value, new value, difference
>   "NEW marked"    the NEW sheet with changed cells yellow, added rows green
> Numbers equal within --tol are treated as equal.
> 
> Example
>     python compare_workbooks.py --old ar_v1.xlsx --new ar_v2.xlsx --key Invoice
>     python compare_workbooks.py --old tb_nov.xlsx --new tb_dec.xlsx --sheet TB --key Account --tol 0.01
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--old`，必須）
- 工作表用 --old-sheet 揀；填咗 --key 會按鍵值配對，唔填就逐行比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 可選 | `--key` |

**2. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--new`，必須）
- 工作表用 --new-sheet 揀；欄名要同舊檔一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 可選 | `--key` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `ch.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | - |
| `--new` | `-` | - |
| `--sheet` | `-` | sheet name in both files (default first) |
| `--old-sheet` | `-` | - |
| `--new-sheet` | `-` | - |
| `--key` | `-` | key column(s), comma separated |
| `--tol` | `1e-06` | - |
| `--out` | `Compare_Result.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def same(a, b, tol)`（第 39 行）
- 函式 `def main()`（第 48 行）

## 執行方式
```powershell
python store/excel/compare_workbooks.py --old <值> --new <值>
```
