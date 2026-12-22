# 用戶回饋問卷結果分析

- **檔案路徑**：`store/excel/uat_survey_analysis.py`
- **分類**：📊 Excel / 對數
- **規模**：219 行 · 10867 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整理 UAT 問卷評分同文字意見，按模組計平均分、低分原因同未回覆人員。

> **程式碼內註解（Docstring）**：
> 用戶回饋問卷結果分析 (covers n300_py_117)
> 
> 整理 UAT 問卷評分同文字意見，按模組計平均分、低分原因同未回覆人員。
> 
> Input :
>     --answers    問卷答案表，欄位：Name、Module、Score，可加 Comment、Question（必填）
>     --people     應回覆名單，欄位：Name，可加 Department
>     --low        幾多分或以下當低分（預設 2）
>     --max        滿分（預設 5）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Survey.xlsx，工作表：By Module、By Question、Low Scores、Comments、No Reply
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_survey_analysis.py --answers answers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--answers`，必須）
- 問卷答案表，欄位：Name、Module、Score，可加 Comment、Question

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Module | 必填 | 模組、功能模組 |
| Score | 必填 | - |
| Comment | 可選 | - |
| Question | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--people`，可選）
- 應回覆名單，欄位：Name，可加 Department

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Department | 可選 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Name=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--answers` | `-` | 問卷答案表，欄位：Name、Module、Score，可加 Comment、Question（必填） |
| `--people` | `-` | 應回覆名單，欄位：Name，可加 Department |
| `--low` | `2` | 幾多分或以下當低分 |
| `--max` | `5` | 滿分 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/excel/uat_survey_analysis.py --answers <值> --people <值>
```
