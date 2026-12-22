# 風險為本測試優先次序計算

- **檔案路徑**：`store/excel/uat_risk_priority.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 9887 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用影響程度乘發生機會再加改動頻率計分，將個案分成必測、應測、可延後三級。

> **程式碼內註解（Docstring）**：
> 風險為本測試優先次序計算 (covers n300_py_009)
> 
> 用影響程度乘發生機會再加改動頻率計分，將個案分成必測、應測、可延後三級。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title（必填）
>     --must       必測分數下限（0 至 100）（預設 60）
>     --should     應測分數下限（預設 30）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Risk_Priority.xlsx，按分數排序並分必測、應測、可延後
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_risk_priority.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Change | 可選 | - |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title（必填） |
| `--must` | `60` | 必測分數下限（0 至 100） |
| `--should` | `30` | 應測分數下限 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/uat_risk_priority.py --cases <值> --must <值>
```
