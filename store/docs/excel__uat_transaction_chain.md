# UAT 銷售與採購交易鏈資料產生器

- **檔案路徑**：`store/excel/uat_transaction_chain.py`
- **分類**：📊 Excel / 對數
- **規模**：128 行 · 6690 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生互相對得上嘅報價、訂單、送貨同發票資料，並可加入部分送貨、多次開單等情況。

> **程式碼內註解（Docstring）**：
> UAT 銷售與採購交易鏈資料產生器 (covers n300_py_017)
> 
> 產生互相對得上嘅報價、訂單、送貨同發票資料，並可加入部分送貨、多次開單等情況。
> 
> Input :
>     --count      銷售鏈數量（預設 20）
>     --side       sales 係銷售鏈，purchase 係採購鏈（預設 sales）
>     --seed       隨機種子（預設 1）
>     --start      第一張單日期（預設 2026-01-05）
> Output:
>     UAT_Chain.xlsx，工作表：Quotes、Orders、Deliveries、Invoices、Check；包括分批送貨、部分開單同取消
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_transaction_chain.py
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
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--count` | `20` | 銷售鏈數量 |
| `--side` | `sales` | sales 係銷售鏈，purchase 係採購鏈 |
| `--seed` | `1` | 隨機種子 |
| `--start` | `2026-01-05` | 第一張單日期 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def out_path(out, src, name)`（第 35 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 47 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 87 行）
- 函式 `def main()`（第 114 行）

## 執行方式
```powershell
python store/excel/uat_transaction_chain.py --count <值> --side <值>
```
