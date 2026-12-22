# 登入紀錄異常測試報告

- **檔案路徑**：`store/web/login_log_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：244 行 · 11988 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
分析登入匯出檔，核對失敗鎖定、閒置登出同非辦公時間登入是否符合預期。

> **程式碼內註解（Docstring）**：
> 登入紀錄異常測試報告 (covers n300_py_104)
> 
> 分析登入匯出檔，核對失敗鎖定、閒置登出同非辦公時間登入是否符合預期。
> 
> Input :
>     --log        登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）（必填）
>     --max-fails  連續失敗幾多次應該鎖定（預設 5）
>     --idle       閒置幾多分鐘應該自動登出（預設 30）
>     --hours      辦公時間（預設 08:00-20:00）
>     --holidays   公眾假期表，欄位：Date
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Login_Check.xlsx，工作表：Issues、By User
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python login_log_check.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Event | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--holidays`，可選）
- 公眾假期表，欄位：Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--log` | `-` | 登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）（必填） |
| `--max-fails` | `5` | 連續失敗幾多次應該鎖定 |
| `--idle` | `30` | 閒置幾多分鐘應該自動登出 |
| `--hours` | `08:00-20:00` | 辦公時間 |
| `--holidays` | `-` | 公眾假期表，欄位：Date |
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
- 函式 `def main()`（第 224 行）

## 執行方式
```powershell
python store/web/login_log_check.py --log <值> --max-fails <值>
```
