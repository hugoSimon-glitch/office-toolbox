# 變更請求影響範圍分析

- **檔案路徑**：`store/excel/uat_change_impact.py`
- **分類**：📊 Excel / 對數
- **規模**：247 行 · 11752 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入變更涉及嘅模組同欄位，對照個案標籤，列出受影響個案同建議回歸測試清單。

> **程式碼內註解（Docstring）**：
> 變更請求影響範圍分析 (covers n300_py_015)
> 
> 輸入變更涉及嘅模組同欄位，對照個案標籤，列出受影響個案同建議回歸測試清單。
> 
> Input :
>     --changes    變更表，欄位：Change ID、Module，可加 Field、Description（必填）
>     --cases      個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Impact.xlsx，工作表：Impacted Cases、Changes（標示冇個案覆蓋嘅變更）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_change_impact.py --changes changes.xlsx --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--changes`，必須）
- 變更表，欄位：Change ID、Module，可加 Field、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Change ID | 必填 | - |
| Module | 必填 | 模組、功能模組 |
| Field | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**2. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 必填 | 模組、功能模組 |
| Steps | 可選 | 步驟、測試步驟 |
| Expected | 可選 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |
| Tags | 可選 | - |
| Priority | 可選 | 優先級、優先次序 |

**唔同名點算**：欄名唔同：填 --map，例如 Change ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--changes` | `-` | 變更表，欄位：Change ID、Module，可加 Field、Description（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 99 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 114 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 127 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 132 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 144 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 184 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 190 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def run(a)`（第 206 行）
- 函式 `def main()`（第 230 行）

## 執行方式
```powershell
python store/excel/uat_change_impact.py --changes <值> --cases <值>
```
