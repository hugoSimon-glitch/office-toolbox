# 員工佣金 / 花紅階梯式計算器

- **檔案路徑**：`store/tax_finance/commission_tiers.py`
- **分類**：💰 稅務 / 財務
- **規模**：127 行 · 5898 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取銷售業績自動套用唔同達標檔位計出應發佣金。

> **程式碼內註解（Docstring）**：
> 員工佣金 / 花紅階梯式計算器 (covers py2_acc_08)
> 
> Input : 1. sales file (Excel/CSV) with Employee and Sales (one row per employee,
>            or many rows that are summed per employee)
>         2. tiers, either --tiers "0:0,100000:2,300000:3.5,500000:5"
>            (from-amount : rate %) or --tiers-file with columns From, Rate %
>         --mode slab        whole sales amount at the rate of the highest tier reached
>                progressive each part of sales at its own tier rate (like tax bands)
>         --cap optional maximum commission per employee.
> Output: Excel "Commission" (sales, tier reached, rate, commission, breakdown),
>         "Tiers" (the table used) and "Total".
> 
> Example
>     python commission_tiers.py --input sales_q4.xlsx --tiers "0:0,100000:2,300000:3.5"
>     python commission_tiers.py --input sales.csv --tiers-file tiers.xlsx --mode progressive --cap 50000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| Sales | 必填 | `--sales-col` |

**2. 第一張工作表（名稱任意）**（參數 `--tiers-file`，同其他來源揀一樣）
- 唔用檔案可以改用 --tiers

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From | 必填 | - |
| Rate % | 必填 | - |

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
| `--emp-col` | `Employee` | - |
| `--sales-col` | `Sales` | - |
| `--tiers` | `-` | - |
| `--tiers-file` | `-` | - |
| `--mode` | `slab` | - |
| `--cap` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 26 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def calc(sales, tiers, mode)`（第 70 行）
- 函式 `def main()`（第 87 行）

## 執行方式
```powershell
python store/tax_finance/commission_tiers.py --input <值> --emp-col <值>
```
