# 上線後首日核對清單產生器

- **檔案路徑**：`store/excel/golive_day1_checklist.py`
- **分類**：📊 Excel / 對數
- **規模**：205 行 · 10675 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按模組產生首日交易、介面、餘額同報表核對表，並附負責人同時間欄。

> **程式碼內註解（Docstring）**：
> 上線後首日核對清單產生器 (covers n300_py_116)
> 
> 按模組產生首日交易、介面、餘額同報表核對表，並附負責人同時間欄。
> 
> Input :
>     --modules    模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）（必填）
>     --date       上線日期（必填）
>     --start      第一項檢查時間（預設 09:00）
>     --interfaces 介面表，欄位：Name，可加 Module、Time
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     GoLive_Day1.xlsx，每個模組有交易、介面、餘額同報表檢查，另有問題記錄表
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python golive_day1_checklist.py --modules modules.xlsx --date date
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--modules`，必須）
- 模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Owner | 可選 | 負責人、Assignee |
| Items | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--interfaces`，可選）
- 介面表，欄位：Name，可加 Module、Time

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Module | 可選 | 模組、功能模組 |
| Time | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Module=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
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
| `--modules` | `-` | 模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）（必填） |
| `--date` | `-` | 上線日期（必填） |
| `--start` | `09:00` | 第一項檢查時間 |
| `--interfaces` | `-` | 介面表，欄位：Name，可加 Module、Time |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 186 行）

## 執行方式
```powershell
python store/excel/golive_day1_checklist.py --modules <值> --date <值>
```
