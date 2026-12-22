# 三方對數 (PO vs GRN vs Invoice)

- **檔案路徑**：`store/excel/three_way_match.py`
- **分類**：📊 Excel / 對數
- **規模**：134 行 · 6351 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動比對採購單、收貨單與供應商發票數量及單價差異。

> **程式碼內註解（Docstring）**：
> 三方對數 PO vs GRN vs Invoice (covers py2_acc_09)
> 
> Input : three files (Excel/CSV), each with PO No. and Item columns:
>           --po       PO No., Item, Qty, Unit Price
>           --grn      PO No., Item, Qty            (goods received, many GRNs summed)
>           --invoice  PO No., Item, Qty, Unit Price (many invoices summed; price = weighted)
>         Tolerances: --qty-tol (units, default 0) and --price-tol (%, default 0.5).
> Output: Excel with
>           "Match"      one row per PO line: ordered, received, invoiced qty and price,
>                        amount, Status (MATCHED / QTY: INV>GRN / PRICE DIFF / NO GRN /
>                        NO INVOICE / NOT ON PO ...)
>           "Exceptions" only lines that are not MATCHED
>           "Summary"    count and amount by Status
> 
> Example
>     python three_way_match.py --po po.xlsx --grn grn.xlsx --invoice inv.xlsx
>     python three_way_match.py --po po.csv --grn grn.csv --invoice inv.csv --qty-tol 1 --price-tol 1
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--po`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |
| Unit Price | 必填 | `--price-col` |

**2. 第一張工作表（名稱任意）**（參數 `--grn`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |

**3. 第一張工作表（名稱任意）**（參數 `--invoice`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |
| Unit Price | 必填 | `--price-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--po` | `-` | - |
| `--grn` | `-` | - |
| `--invoice` | `-` | - |
| `--po-col` | `PO No.` | - |
| `--item-col` | `Item` | - |
| `--qty-col` | `Qty` | - |
| `--price-col` | `Unit Price` | - |
| `--qty-tol` | `0` | - |
| `--price-tol` | `0.5` | %% |
| `--out` | `three_way_match.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 27 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 55 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def load(path, a, with_price)`（第 66 行）
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/three_way_match.py --po <值> --grn <值>
```
