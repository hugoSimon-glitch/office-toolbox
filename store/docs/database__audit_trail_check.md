# 審計紀錄欄位完整度檢查

- **檔案路徑**：`store/database/audit_trail_check.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：220 行 · 10984 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查改動紀錄是否有用戶、時間、舊值、新值同單據編號，並列出漏記交易。

> **程式碼內註解（Docstring）**：
> 審計紀錄欄位完整度檢查 (covers n300_py_098)
> 
> 檢查改動紀錄是否有用戶、時間、舊值、新值同單據編號，並列出漏記交易。
> 
> Input :
>     --audit      審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action（必填）
>     --txns       改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記）
>     --generic    唔應該出現嘅共用帳戶（預設 system;admin;sa;root;batch）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Audit_Trail_Check.xlsx，工作表：Issues、Missing Log、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python audit_trail_check.py --audit audit.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--audit`，必須）
- 審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Document | 必填 | - |
| Old | 必填 | - |
| New | 必填 | - |
| Field | 可選 | - |
| Action | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--txns`，可選）
- 改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| User | 可選 | 用戶、使用者 |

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--audit` | `-` | 審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action（必填） |
| `--txns` | `-` | 改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記） |
| `--generic` | `system;admin;sa;root;batch` | 唔應該出現嘅共用帳戶 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 202 行）

## 執行方式
```powershell
python store/database/audit_trail_check.py --audit <值> --txns <值>
```
