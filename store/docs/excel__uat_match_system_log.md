# 測試結果與系統操作紀錄時間配對

- **檔案路徑**：`store/excel/uat_match_system_log.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 10546 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將測試執行時間同系統操作紀錄按用戶及時間窗配對，搵出每個個案對應交易編號。

> **程式碼內註解（Docstring）**：
> 測試結果與系統操作紀錄時間配對 (covers n300_py_044)
> 
> 將測試執行時間同系統操作紀錄按用戶及時間窗配對，搵出每個個案對應交易編號。
> 
> Input :
>     --tests      測試執行表，欄位：Case ID、User、Start，可加 End（必填）
>     --system     系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action（必填）
>     --window     結束後再容許幾多分鐘；冇 End 就由 Start 起計（預設 5）
>     --shift      系統時間要加幾多小時先等於測試員時間（預設 0）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Log_Match.xlsx，工作表：Matches、Cases Without Log、Unmatched Log
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_match_system_log.py --tests tests.xlsx --system system.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tests`，必須）
- 測試執行表，欄位：Case ID、User、Start，可加 End

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| User | 必填 | 用戶、使用者 |
| Start | 必填 | - |
| End | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--system`，必須）
- 系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Txn | 必填 | - |
| Action | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tests` | `-` | 測試執行表，欄位：Case ID、User、Start，可加 End（必填） |
| `--system` | `-` | 系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action（必填） |
| `--window` | `5` | 結束後再容許幾多分鐘；冇 End 就由 Start 起計 |
| `--shift` | `0` | 系統時間要加幾多小時先等於測試員時間 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def day(series)`（第 106 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_match_system_log.py --tests <值> --system <值>
```
