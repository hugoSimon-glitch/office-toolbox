# 隨機抽樣工具 (Audit Sampling Generator)

- **檔案路徑**：`store/tax_finance/audit_sampling.py`
- **分類**：💰 稅務 / 財務
- **規模**：177 行 · 8899 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
支援分層抽樣與固定隨機種子 (Seed)，輸出審計抽查樣本表。

> **程式碼內註解（Docstring）**：
> 隨機抽樣工具 Audit Sampling Generator (covers py2_xl_08)
> 
> Input : --input population (Excel/CSV), e.g. all journal lines or invoices.
>         Methods (--method):
>           random      simple random sample of --n rows
>           stratified  --strata-col splits the population (e.g. Account, Branch);
>                       --n is shared out in proportion to each stratum's size
>                       (at least --min-per-stratum each), or --per-stratum K
>           mus         monetary unit sampling on --amount-col: systematic
>                       selection by cumulative amount with a random start, so
>                       bigger items are more likely to be picked
>         --key-items X: every row with |amount| >= X is selected in full first
>         (key items), and the sample is drawn from the rest.
>         --seed fixes the random numbers so the same sample can be re-performed
>         (write the seed in your working paper).
> Output: Excel (--out) with
>           "Sample"      selected rows with Selection Reason and Sample No.
>           "Parameters"  method, seed, n, population count and amount, interval
>                         (MUS), key-item threshold, date and time
>           "Strata"      population and sample count / amount per stratum
> 
> Example
>     python audit_sampling.py --input je_2026.xlsx --method random --n 25 --seed 2026
>     python audit_sampling.py --input sales_inv.xlsx --method stratified --strata-col Branch --n 40 --seed 7
>     python audit_sampling.py --input ap_payments.xlsx --method mus --amount-col Amount --n 30 --key-items 500000 --seed 11
> 
> Dependencies: pandas, openpyxl (numpy comes with pandas)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 母體清單，其他欄照輸出；mus 要有金額欄，stratified 要有分層欄

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --amount-col 填嘅欄名） | 可選 | `--amount-col` |
| （你用 --strata-col 填嘅欄名） | 可選 | `--strata-col` |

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
- `numpy` — 數值運算與陣列計算
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--method` | `random` | - |
| `--n` | `25` | - |
| `--seed` | `-` | - |
| `--amount-col` | `-` | - |
| `--strata-col` | `-` | - |
| `--per-stratum` | `-` | - |
| `--min-per-stratum` | `1` | - |
| `--key-items` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 38 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 43 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 71 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 82 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 91 行）

## 執行方式
```powershell
python store/tax_finance/audit_sampling.py --input <值> --method <值>
```
