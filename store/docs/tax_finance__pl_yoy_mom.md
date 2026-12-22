# 損益表同比 / 環比變動分析 (YoY / MoM)

- **檔案路徑**：`store/tax_finance/pl_yoy_mom.py`
- **分類**：💰 稅務 / 財務
- **規模**：130 行 · 6131 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動計算各費用項目嘅月度與年度增減金額及百分比。

> **程式碼內註解（Docstring）**：
> 損益表同比 / 環比變動分析 YoY / MoM (covers py2_acc_07)
> 
> Input : P&L by month (Excel/CSV), either
>           long format: Account, Period (YYYY-MM or a date), Amount
>           wide format: Account + one column per month (headers like 2026-11, Nov-2026)
>         --period chooses the month to analyse (default: latest in the file).
> Output: Excel "Variance": for each account
>           current month, prior month, MoM change and %,
>           same month last year, YoY change and %,
>           year-to-date this year vs YTD last year;
>         rows where |%| > --pct and |change| > --amt are flagged "REVIEW".
>         "Flagged" lists only those rows.
> 
> Example
>     python pl_yoy_mom.py --input pl_monthly.xlsx
>     python pl_yoy_mom.py --input pl_long.csv --period 2026-11 --pct 15 --amt 10000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 直表：Account、Period、Amount；橫表：Account 加每月一欄，例如 2026-11

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--account-col` |
| Period | 可選 | `--period-col` |
| Amount | 可選 | `--amt-col` |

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
| `--account-col` | `Account` | - |
| `--period-col` | `Period` | - |
| `--amt-col` | `Amount` | - |
| `--period` | `-` | YYYY-MM to analyse (default latest) |
| `--pct` | `20` | - |
| `--amt` | `5000` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 27 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 32 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 60 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_period(x)`（第 71 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/tax_finance/pl_yoy_mom.py --input <值> --account-col <值>
```
