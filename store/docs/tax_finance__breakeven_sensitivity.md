# 損益兩平點 (Break-even) 敏感度分析

- **檔案路徑**：`store/tax_finance/breakeven_sensitivity.py`
- **分類**：💰 稅務 / 財務
- **規模**：116 行 · 5904 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
測試售價、變動成本同固定成本變動下嘅盈虧平衡量。

> **程式碼內註解（Docstring）**：
> 損益兩平點 Break-even 敏感度分析 (covers py2_acc_10)
> 
> Input : command-line figures (no file needed)
>           --price  selling price per unit
>           --vc     variable cost per unit
>           --fc     fixed costs for the period
>           --steps  % changes to test, default "-20,-10,-5,0,5,10,20"
>           --target-profit optional profit target
> Output: Excel with
>           "Base"          contribution margin, CM ratio, break-even units and sales,
>                           units for target profit, margin of safety (if --volume given)
>           "Price x VC"    grid of break-even units when price and variable cost change
>           "FC sensitivity" break-even units when fixed costs change
>           "One-way"       effect of each driver alone (tornado-style table)
>         Cells where price <= variable cost show "NO BE" (never breaks even).
> 
> Example
>     python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000
>     python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000 --volume 12000 --target-profit 100000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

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
- **Python 標準庫**：`argparse`, `math`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--price` | `-` | - |
| `--vc` | `-` | - |
| `--fc` | `-` | - |
| `--steps` | `-20,-10,-5,0,5,10,20` | - |
| `--volume` | `-` | expected sales units, for margin of safety |
| `--target-profit` | `0` | - |
| `--out` | `breakeven.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 29 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 57 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def be_units(price, vc, fc, profit)`（第 68 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/tax_finance/breakeven_sensitivity.py --price <值> --vc <值>
```
