# 並行運行每日結果比較 (Parallel Run)

- **檔案路徑**：`store/tax_finance/parallel_run_compare.py`
- **分類**：💰 稅務 / 財務
- **規模**：258 行 · 12000 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
逐日比較舊新系統交易數、金額同重要報表，將已解釋時差同真正差異分開。

> **程式碼內註解（Docstring）**：
> 並行運行每日結果比較 (Parallel Run) (covers n300_py_075)
> 
> 逐日比較舊新系統交易數、金額同重要報表，將已解釋時差同真正差異分開。
> 
> Input :
>     --old        舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填）
>     --new        新系統每日結果表，欄位同上（必填）
>     --explained  已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Parallel_Run.xlsx，工作表：Daily、By Report、Unexplained
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python parallel_run_compare.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Count | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Count | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--explained`，可選）
- Amount＝新減舊

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Reason | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Date=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填） |
| `--new` | `-` | 新系統每日結果表，欄位同上（必填） |
| `--explained` | `-` | 已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def sums(d, cols, amount)`（第 185 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 198 行）
- 函式 `def main()`（第 239 行）

## 執行方式
```powershell
python store/tax_finance/parallel_run_compare.py --old <值> --new <值>
```
