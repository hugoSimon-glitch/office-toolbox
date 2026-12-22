# Intercompany 集團往來對帳表

- **檔案路徑**：`store/excel/ic_recon.py`
- **分類**：📊 Excel / 對數
- **規模**：119 行 · 4866 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動比對兩間關聯公司明細，找出單邊入帳與金額差異。

> **程式碼內註解（Docstring）**：
> Intercompany reconciliation (covers py_acc_01).
> 
> Compares the intercompany ledgers of two related companies by reference
> number and lists one-sided entries and amount differences.
> 
> Input : two Excel/CSV files (or two sheets of one workbook) that each have
>         a reference column and an amount column.
> Output: Excel with sheets "Exceptions" (only problems) and "All" (every Ref).
> 
> Example
>     python ic_recon.py --a CoA.xlsx --b CoB.xlsx --out IC_Diff.xlsx
>     python ic_recon.py --a group.xlsx --sheet-a CoA --b group.xlsx --sheet-b CoB --b-sign -1
> 
> Assumptions (change with options)
>     --ref-col  Ref      reference / invoice number column
>     --amt-col  Amount   amount column
>     --b-sign   1        use -1 if company B books the opposite sign
>     Duplicate refs on the same side are summed first. Amounts rounded to 2 dp.
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--a`，必須）
- 工作表用 --sheet-a 揀

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**2. 第一張工作表（名稱任意）**（參數 `--b`，必須）
- 工作表用 --sheet-b 揀；欄名要同 A 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `exc.to_excel()` 輸出報表或檔案
- `out.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--a` | `-` | file for company A |
| `--b` | `-` | file for company B |
| `--sheet-a` | `-` | - |
| `--sheet-b` | `-` | - |
| `--ref-col` | `Ref` | - |
| `--amt-col` | `Amount` | - |
| `--b-sign` | `1.0` | - |
| `--tolerance` | `0.005` | - |
| `--out` | `IC_Diff.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def norm_key(s)`（第 39 行） — Text key: strip spaces, drop a trailing '.0' that Excel adds to numbers.
- 函式 `def load_side(path, sheet, ref_col, amt_col, sign)`（第 44 行）
- 函式 `def autofit(ws, money_cols)`（第 56 行）
- 函式 `def main()`（第 67 行）

## 執行方式
```powershell
python store/excel/ic_recon.py --a <值> --b <值>
```
