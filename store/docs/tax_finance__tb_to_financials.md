# Trial Balance 一鍵映射至 P&L / BS

- **檔案路徑**：`store/tax_finance/tb_to_financials.py`
- **分類**：💰 稅務 / 財務
- **規模**：142 行 · 6600 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據科目對照表 (Mapping Table) 將 TB 自動匯總成財務報表。

> **程式碼內註解（Docstring）**：
> Trial Balance -> P&L and Balance Sheet using a mapping table (covers py_acc_10).
> 
> Input : 1. TB (Excel/CSV): Account, Name, Balance  (Dr +, Cr -)
>            or Debit / Credit columns: --debit-col Debit --credit-col Credit
>         2. Mapping (Excel/CSV): Account, Statement (PL / BS), Line, Order
>            - Line  = caption, e.g. "Revenue", "Staff costs", "Trade receivables"
>            - Order = sort order of the caption on the statement (number)
>            A mapping row may use a range: Account "4000-4999" covers all
>            numeric accounts in that range (exact codes win over ranges).
> Output: Excel with
>            "P&L"           captions with amounts (income shown positive) and
>                            Profit / (loss) for the period
>            "Balance Sheet" captions, Net assets, Equity incl. current profit
>            "Mapped TB"     every TB line with its caption
>            "Unmapped"      TB accounts with no mapping (fix these first!)
> Checks printed: TB total = 0, BS balances after adding P&L.
> 
> Example
>     python tb_to_financials.py --tb tb_dec.xlsx --map coa_mapping.xlsx --title "ABC Ltd FY2026"
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tb`，必須）
- 借方正數；分開借貸兩欄就填 --debit-col、--credit-col，唔使 Balance

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Name | 必填 | `--name-col` |
| Balance | 必填 | `--bal-col` |
| （你用 --debit-col 填嘅欄名） | 可選 | `--debit-col` |
| （你用 --credit-col 填嘅欄名） | 可選 | `--credit-col` |

**2. 第一張工作表（名稱任意）**（參數 `--map`，必須）
- Statement＝PL / BS；Account 可以寫範圍，例如 4000-4999

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Statement | 必填 | - |
| Line | 必填 | - |
| Order | 可選 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tb` | `-` | - |
| `--map` | `-` | - |
| `--acct-col` | `Account` | - |
| `--name-col` | `Name` | - |
| `--bal-col` | `Balance` | - |
| `--debit-col` | `-` | - |
| `--credit-col` | `-` | - |
| `--title` | `Financial statements` | - |
| `--out` | `Financials_from_TB.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 34 行）
- 函式 `def key(s)`（第 41 行）
- 函式 `def build_lookup(mp)`（第 45 行）
- 函式 `def lookup(acct, exact, ranges)`（第 59 行）
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/tax_finance/tb_to_financials.py --tb <值> --map <值>
```
