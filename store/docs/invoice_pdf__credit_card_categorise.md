# 個人/公司信用卡帳單分類與核對

- **檔案路徑**：`store/invoice_pdf/credit_card_categorise.py`
- **分類**：🧾 發票 / PDF
- **規模**：107 行 · 5207 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據商戶關鍵字字典自動將卡數歸類至對應費用科目。

> **程式碼內註解（Docstring）**：
> 個人/公司信用卡帳單分類與核對 (covers py2_acc_05)
> 
> Input : 1. card statement (Excel/CSV) with Date, Description (merchant), Amount
>         2. keyword map (Excel/CSV) with Keyword, Account and optional Note
>            e.g.  UBER -> Travel - local transport;  AWS -> IT - cloud hosting
>         Matching is case-insensitive "contains"; when several keywords match,
>         the longest keyword wins (so "APPLE.COM/BILL" beats "APPLE").
>         Optional --total: the statement total, to check the sum of lines.
> Output: Excel with "Categorised" (each line + Account + matched keyword),
>         "By account" (totals), "Unmatched" (lines needing a new keyword),
>         and "Check" (sum of lines vs --total).
> 
> Example
>     python credit_card_categorise.py --statement card_dec.xlsx --map card_keywords.xlsx
>     python credit_card_categorise.py --statement card.csv --map map.csv --total 28431.50 --out card_dec_coded.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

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
| `--statement` | `-` | - |
| `--map` | `-` | - |
| `--desc-col` | `Description` | - |
| `--amt-col` | `Amount` | - |
| `--total` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 26 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/invoice_pdf/credit_card_categorise.py --statement <值> --map <值>
```
