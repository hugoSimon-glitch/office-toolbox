# 外幣餘額月底匯率重估 (FX Revaluation)

- **檔案路徑**：`store/tax_finance/fx_revaluation.py`
- **分類**：💰 稅務 / 財務
- **規模**：111 行 · 5285 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
套用月底收市匯率計算港幣等值與未實現匯兌損益。

> **程式碼內註解（Docstring）**：
> Month-end FX revaluation of foreign-currency balances (covers py_acc_06).
> 
> Input : 1. balances file (Excel/CSV): Account, Currency, FCY Balance, Book HKD
>            (signed: Dr +, Cr -)
>         2. rates file (Excel/CSV): Currency, Rate   (HKD per 1 unit, month-end close)
>            or give rates on the command line: --rate USD=7.78 --rate EUR=8.45
> Output: Excel with
>           "Revaluation" - each account: rate, revalued HKD, unrealised gain/(loss)
>           "By currency" - totals per currency
>           "Journal"     - suggested entry: each account Dr/Cr the difference,
>                           contra to the FX gain/loss account (--gl-account)
>         HKD balances use rate 1; missing rates are flagged "NO RATE".
> 
> Example
>     python fx_revaluation.py --balances fx_bal.xlsx --rates rates.xlsx --period 2026-12
>     python fx_revaluation.py --balances fx_bal.xlsx --rate USD=7.7810 --rate RMB=1.0702
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--balances`，必須）
- 借方正數、貸方負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Currency | 必填 | `--ccy-col` |
| FCY Balance | 必填 | `--fcy-col` |
| Book HKD | 必填 | `--book-col` |

**2. 第一張工作表（名稱任意）**（參數 `--rates`，同其他來源揀一樣）
- 每 1 外幣兌 HKD；唔用檔案可以改用 --rate

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Currency | 必填 | `--ccy-col` |
| Rate | 必填 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `by_ccy.to_excel()` 輸出報表或檔案
- `journal.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `rev.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--balances` | `-` | - |
| `--rates` | `-` | file with Currency, Rate |
| `--rate` | `-` | CCY=rate, can repeat |
| `--acct-col` | `Account` | - |
| `--ccy-col` | `Currency` | - |
| `--fcy-col` | `FCY Balance` | - |
| `--book-col` | `Book HKD` | - |
| `--base` | `HKD` | - |
| `--gl-account` | `Unrealised FX gain/loss` | - |
| `--period` | `-` | - |
| `--out` | `FX_Revaluation.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def main()`（第 37 行）

## 執行方式
```powershell
python store/tax_finance/fx_revaluation.py --balances <值> --rates <值>
```
