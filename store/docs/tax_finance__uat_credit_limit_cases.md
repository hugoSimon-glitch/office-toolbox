# 信貸額度測試情景資料產生器

- **檔案路徑**：`store/tax_finance/uat_credit_limit_cases.py`
- **分類**：💰 稅務 / 財務
- **規模**：113 行 · 5628 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生剛好到額、超額、過期同凍結客戶情景，每項附預期批核或阻擋結果。

> **程式碼內註解（Docstring）**：
> 信貸額度測試情景資料產生器 (covers n300_py_027)
> 
> 產生剛好到額、超額、過期同凍結客戶情景，每項附預期批核或阻擋結果。
> 
> Input :
>     --limit      信貸額度（預設 100000）
>     --grace      容許超出百分比（預設 0）
>     --overdue-days 逾期幾多日就要阻擋（預設 60）
> Output:
>     UAT_Credit_Limit.xlsx，每個情景附客戶結欠、今次訂單同預期結果
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_credit_limit_cases.py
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
| `--limit` | `100000` | 信貸額度 |
| `--grace` | `0` | 容許超出百分比 |
| `--overdue-days` | `60` | 逾期幾多日就要阻擋 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/tax_finance/uat_credit_limit_cases.py --limit <值> --grace <值>
```
