# 培訓出席與測試資格核對

- **檔案路徑**：`store/excel/training_check.py`
- **分類**：📊 Excel / 對數
- **規模**：205 行 · 10314 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較培訓出席紀錄同測試員名單，列出未受訓但已分派個案嘅人。

> **程式碼內註解（Docstring）**：
> 培訓出席與測試資格核對 (covers n300_py_118)
> 
> 比較培訓出席紀錄同測試員名單，列出未受訓但已分派個案嘅人。
> 
> Input :
>     --training   培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date（必填）
>     --testers    測試員分派表，欄位：Name、Case ID，可加 Module（必填）
>     --courses    模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Training_Check.xlsx，工作表：Testers、Affected Cases、Untrained
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python training_check.py --training training.xlsx --testers testers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--training`，必須）
- 培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Course | 必填 | - |
| Attended | 必填 | - |
| Date | 可選 | 日期 |

**2. 第一張工作表（名稱任意）**（參數 `--testers`，必須）
- 測試員分派表，欄位：Name、Case ID，可加 Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 可選 | 模組、功能模組 |

**3. 第一張工作表（名稱任意）**（參數 `--courses`，可選）
- 模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Course | 必填 | - |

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
| `--training` | `-` | 培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date（必填） |
| `--testers` | `-` | 測試員分派表，欄位：Name、Case ID，可加 Module（必填） |
| `--courses` | `-` | 模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 99 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 104 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 116 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 156 行）
- 函式 `def main()`（第 187 行）

## 執行方式
```powershell
python store/excel/training_check.py --training <值> --testers <值>
```
