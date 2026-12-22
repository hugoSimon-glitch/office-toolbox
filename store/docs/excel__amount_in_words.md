# 金額大寫英文 / 繁體中文自動轉換欄

- **檔案路徑**：`store/excel/amount_in_words.py`
- **分類**：📊 Excel / 對數
- **規模**：206 行 · 8001 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動將發票總額轉換為支票/正式收據大寫文字。

> **程式碼內註解（Docstring）**：
> 金額大寫英文 / 繁體中文自動轉換欄 (covers py2_xl_06)
> 
> Input : --input Excel/CSV and --amount-col (e.g. "Total"). Or one amount on the
>         command line with --amount 12345.67 to just print it.
>         --currency for the English wording (default "HONG KONG DOLLARS"),
>         --cn-prefix for the Chinese (default "港幣").
> Output: the file with two new columns next to the amount:
>           "Amount in Words (EN)"  HONG KONG DOLLARS TWELVE THOUSAND THREE HUNDRED
>                                   AND FORTY-FIVE AND CENTS SIXTY-SEVEN ONLY
>           "金額大寫"               港幣壹萬貳仟叁佰肆拾伍元陸角柒分
>                                   (whole dollars end with 整)
>         saved as <name>_words.xlsx. Amounts are rounded to 2 decimals first;
>         negative amounts get "MINUS" / "負"; blank or text cells are left blank.
> 
> Example
>     python amount_in_words.py --amount 12345.67
>     python amount_in_words.py --input cheques.xlsx --amount-col Amount
>     python amount_in_words.py --input receipts.csv --amount-col Total --currency "US DOLLARS" --cn-prefix 美元
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 只轉一個金額可以唔使檔案，用 --amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --amount-col 填嘅欄名） | 必填 | `--amount-col` |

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
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--amount-col` | `-` | - |
| `--amount` | `-` | - |
| `--currency` | `HONG KONG DOLLARS` | - |
| `--cn-prefix` | `港幣` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def below_1000(n)`（第 91 行）
- 函式 `def en_int(n)`（第 105 行）
- 函式 `def to_en(amount, currency)`（第 120 行）
- 函式 `def cn_section(n)`（第 131 行）
- 函式 `def to_cn(amount, prefix)`（第 145 行）
- 函式 `def main()`（第 180 行）

## 執行方式
```powershell
python store/excel/amount_in_words.py --input <值> --amount-col <值>
```
