# 缺陷清單匯出檔標準化

- **檔案路徑**：`store/excel/defect_standardize.py`
- **分類**：📊 Excel / 對數
- **規模**：216 行 · 11429 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 Jira、Azure DevOps 或自製清單嘅不同欄名統一為標準欄位，並列出未能對應嘅值。

> **程式碼內註解（Docstring）**：
> 缺陷清單匯出檔標準化 (covers n300_py_046)
> 
> 將 Jira、Azure DevOps 或自製清單嘅不同欄名統一為標準欄位，並列出未能對應嘅值。
> 
> Input :
>     --defects    缺陷清單匯出檔（Jira、Azure DevOps 或自製）（必填）
>     --source     來源名稱，會寫入 Source 欄
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defects_Standard.xlsx，工作表：Defects（統一欄名同狀態）、Check（未能對應嘅值）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_standardize.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 任何缺陷匯出檔；常見欄名會自動對照，認唔到就用 --map

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 可選 | 缺陷編號、Bug ID、Issue Key |
| Title | 可選 | 標題、名稱、Summary |
| Status | 可選 | 狀態 |
| Severity | 可選 | 嚴重程度 |
| Priority | 可選 | 優先級、優先次序 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--defects` | `-` | 缺陷清單匯出檔（Jira、Azure DevOps 或自製）（必填） |
| `--source` | `-` | 來源名稱，會寫入 Source 欄 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def day(series)`（第 103 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 116 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 128 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 168 行）
- 函式 `def main()`（第 199 行）

## 執行方式
```powershell
python store/excel/defect_standardize.py --defects <值> --source <值>
```
