# Budget vs Actual 預算差異分析表

- **檔案路徑**：`store/tax_finance/budget_vs_actual.py`
- **分類**：💰 稅務 / 財務
- **規模**：104 行 · 5003 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較預算與實際開支，標示超支金額同百分比異常項目。

> **程式碼內註解（Docstring）**：
> Budget vs Actual variance analysis (covers py_acc_07).
> 
> Input : either one file with Account, Budget, Actual columns, or two files
>         (--budget and --actual), each with Account + Amount, joined by account.
>         Optional column Type: "Revenue" lines are adverse when actual < budget;
>         everything else is treated as cost (adverse when actual > budget).
> Output: Excel "Variance" sheet with Variance, Variance %, Adverse?, Flag;
>         rows that breach BOTH --pct and --amt are red, "Flagged" sheet lists them.
> 
> Example
>     python budget_vs_actual.py --input bva_dec.xlsx --pct 10 --amt 5000
>     python budget_vs_actual.py --budget budget.xlsx --actual tb_dec.xlsx --acct-col "Account Code"
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 一個檔案做法；Type 填 Revenue＝收入

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Budget | 必填 | - |
| Actual | 必填 | - |
| Type | 可選 | `--type-col` |

**2. 第一張工作表（名稱任意）**（參數 `--budget`，同其他來源揀一樣）
- 兩個檔案做法

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Amount | 必填 | `--amount-col` |
| Type | 可選 | `--type-col` |

**3. 第一張工作表（名稱任意）**（參數 `--actual`，同其他來源揀一樣）
- 兩個檔案做法

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Amount | 必填 | `--amount-col` |
| Type | 可選 | `--type-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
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
| `--input` | `-` | one file with Account, Budget, Actual |
| `--budget` | `-` | budget file (Account, Amount) |
| `--actual` | `-` | actual file (Account, Amount) |
| `--acct-col` | `Account` | - |
| `--amount-col` | `Amount` | amount column in --budget/--actual files |
| `--type-col` | `Type` | - |
| `--pct` | `10.0` | flag if |variance %%| >= this |
| `--amt` | `1000.0` | ... and |variance| >= this |
| `--out` | `Budget_vs_Actual.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 26 行）
- 函式 `def main()`（第 33 行）

## 執行方式
```powershell
python store/tax_finance/budget_vs_actual.py --input <值> --budget <值>
```
