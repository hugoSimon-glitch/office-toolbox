# UAT 風險與問題登記分析

- **檔案路徑**：`store/excel/uat_risk_register.py`
- **分類**：📊 Excel / 對數
- **規模**：231 行 · 11306 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
計算風險分數、逾期跟進同冇負責人項目，輸出十大風險同本週改動。

> **程式碼內註解（Docstring）**：
> UAT 風險與問題登記分析 (covers n300_py_114)
> 
> 計算風險分數、逾期跟進同冇負責人項目，輸出十大風險同本週改動。
> 
> Input :
>     --register   風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填）
>     --asof       計至邊日（留空就係今日）
>     --top        列出最高幾多項（預設 10）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Risks.xlsx，工作表：Top、Action Needed、Updated This Week、Heatmap
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_risk_register.py --register register.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--register`，必須）
- 風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Description | 必填 | 描述、內容、說明 |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Owner | 可選 | 負責人、Assignee |
| Due Date | 可選 | 到期日 |
| Status | 可選 | 狀態 |
| Updated | 可選 | - |
| Type | 可選 | 類型 |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--register` | `-` | 風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填） |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--top` | `10` | 列出最高幾多項 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 132 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 144 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def is_closed(v)`（第 184 行）
- 函式 `def run(a)`（第 188 行）
- 函式 `def main()`（第 213 行）

## 執行方式
```powershell
python store/excel/uat_risk_register.py --register <值> --asof <值>
```
