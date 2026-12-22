# 貸款還款表與提早還款比較

- **檔案路徑**：`store/tax_finance/loan_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：143 行 · 7037 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按本金、利率同年期產生還款表，比較額外還款後節省利息同縮短期數。

> **程式碼內註解（Docstring）**：
> 貸款還款表與提早還款比較 (covers n300_py_146)
> 
> 按本金、利率同年期產生還款表，比較額外還款後節省利息同縮短期數。
> 
> Input :
>     --principal  本金（必填）
>     --rate       年利率（百分比），例如 4.5（必填）
>     --years      年期（必填）
>     --start      首次還款日（預設 2026-01-31）
>     --extra      每月額外還款（預設 0）
>     --lump       一次過額外還款（預設 0）
>     --lump-at    第幾期做一次過還款（預設 12）
> Output:
>     Loan_Schedule.xlsx，工作表：Compare、Original、With Extra；每月等額還款，尾期會調整捨入差額
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python loan_schedule.py --principal principal --rate rate --years years
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--principal` | `-` | 本金（必填） |
| `--rate` | `-` | 年利率（百分比），例如 4.5（必填） |
| `--years` | `-` | 年期（必填） |
| `--start` | `2026-01-31` | 首次還款日 |
| `--extra` | `0` | 每月額外還款 |
| `--lump` | `0` | 一次過額外還款 |
| `--lump-at` | `12` | 第幾期做一次過還款 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 32 行）
- 函式 `def out_path(out, src, name)`（第 37 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 49 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 89 行）
- 函式 `def main()`（第 123 行）

## 執行方式
```powershell
python store/tax_finance/loan_schedule.py --principal <值> --rate <值>
```
