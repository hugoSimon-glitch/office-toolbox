# 審批流程歷史核對

- **檔案路徑**：`store/excel/approval_history_check.py`
- **分類**：📊 Excel / 對數
- **規模**：267 行 · 12319 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用系統審批紀錄核對人員次序、額度同自行審批情況，列出違反流程嘅單據。

> **程式碼內註解（Docstring）**：
> 審批流程歷史核對 (covers n300_py_096)
> 
> 用系統審批紀錄核對人員次序、額度同自行審批情況，列出違反流程嘅單據。
> 
> Input :
>     --log        審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action（必填）
>     --limits     額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Approval_History_Check.xlsx，列出自行審批、超出額度、次序錯同跳級
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python approval_history_check.py --log log.xlsx --limits limits.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Amount | 必填 | 金額 |
| Step | 必填 | - |
| Approver | 必填 | - |
| Date | 必填 | 日期 |
| Creator | 可選 | - |
| Action | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--limits`，必須）
- 額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Approver | 必填 | - |
| Limit | 必填 | - |
| Level | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--log` | `-` | 審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action（必填） |
| `--limits` | `-` | 額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 131 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 143 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 183 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 189 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 194 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 208 行）
- 函式 `def main()`（第 250 行）

## 執行方式
```powershell
python store/excel/approval_history_check.py --log <值> --limits <值>
```
