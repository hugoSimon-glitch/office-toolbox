# UAT 測試帳戶準備狀況檢查

- **檔案路徑**：`store/excel/uat_account_ready.py`
- **分類**：📊 Excel / 對數
- **規模**：227 行 · 11169 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對個案所需角色同已建立帳戶，列出欠缺、停用、過期或者多人共用帳戶。

> **程式碼內註解（Docstring）**：
> UAT 測試帳戶準備狀況檢查 (covers n300_py_093)
> 
> 比對個案所需角色同已建立帳戶，列出欠缺、停用、過期或者多人共用帳戶。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Role（多個用 ; 分隔）（必填）
>     --accounts   測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）（必填）
>     --until      UAT 完結日，帳戶要有效到嗰日（留空就係今日）
>     --active     視為可用嘅狀態（預設 Active;Enabled;啟用;有效）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Account_Ready.xlsx，工作表：Roles、Accounts、Blocked Cases
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_account_ready.py --cases cases.xlsx --accounts accounts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Role（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Role | 必填 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--accounts`，必須）
- 測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Role | 必填 | 角色 |
| Status | 必填 | 狀態 |
| Expiry | 可選 | - |
| Tester | 可選 | 測試員、Tested By |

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
| `--cases` | `-` | 個案表，欄位：Case ID、Role（多個用 ; 分隔）（必填） |
| `--accounts` | `-` | 測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）（必填） |
| `--until` | `-` | UAT 完結日，帳戶要有效到嗰日（留空就係今日） |
| `--active` | `Active;Enabled;啟用;有效` | 視為可用嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def day(series)`（第 106 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 119 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 124 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 136 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 176 行）
- 函式 `def main()`（第 208 行）

## 執行方式
```powershell
python store/excel/uat_account_ready.py --cases <值> --accounts <值>
```
