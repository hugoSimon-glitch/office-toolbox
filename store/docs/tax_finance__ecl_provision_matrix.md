# 壞帳撥備矩陣 (ECL 預期信用損失)

- **檔案路徑**：`store/tax_finance/ecl_provision_matrix.py`
- **分類**：💰 稅務 / 財務
- **規模**：161 行 · 7712 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
套用各帳齡區間損失率自動計出 Expected Credit Loss。

> **程式碼內註解（Docstring）**：
> 壞帳撥備矩陣 ECL 預期信用損失 (covers py2_acc_06)
> 
> Simplified approach (HKFRS 9 / IFRS 9 provision matrix) for trade receivables.
> 
> Input : 1. open receivables (Excel/CSV) with Customer, Amount and EITHER
>            Days Overdue OR Due Date (then give --as-at)
>         2. loss rates by bucket, either --rates-file (Excel/CSV with
>            From Days, To Days, Loss Rate %) or on the command line:
>            --rates "current=0.5,1-30=1.5,31-60=4,61-90=10,91-180=30,181+=60"
>            ("current" means not yet due / 0 days overdue or less)
>         Optional column "Specific %" overrides the matrix rate for that row
>         (for customers assessed individually, e.g. in liquidation = 100).
> Output: Excel with "Detail" (bucket, rate, ECL per invoice), "Matrix"
>         (balance, rate, ECL per bucket), "By customer", and "Journal"
>         (movement vs --opening allowance).
> 
> Example
>     python ecl_provision_matrix.py --input ar_open.xlsx --as-at 2026-12-31
>     python ecl_provision_matrix.py --input ar_open.xlsx --rates "current=1,1-90=5,91+=50" --opening 120000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Days Overdue 同 Due Date 至少要有一個

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Customer | 必填 | `--cust-col` |
| Amount | 必填 | `--amt-col` |
| Days Overdue | 可選 | `--days-col` |
| Due Date | 可選 | `--due-col` |
| Specific % | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--rates-file`，同其他來源揀一樣）
- 唔用檔案可以改用 --rates

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From Days | 必填 | - |
| To Days | 必填 | - |
| Loss Rate % | 必填 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--as-at` | `-` | - |
| `--rates` | `-` | - |
| `--rates-file` | `-` | - |
| `--cust-col` | `Customer` | - |
| `--amt-col` | `Amount` | - |
| `--days-col` | `Days Overdue` | - |
| `--due-col` | `Due Date` | - |
| `--opening` | `-` | loss allowance brought forward |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def parse_rates(text)`（第 76 行）
- 函式 `def to_date(series)`（第 91 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/tax_finance/ecl_provision_matrix.py --input <值> --as-at <值>
```
