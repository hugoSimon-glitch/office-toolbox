# 按測試編號自動建立證據資料夾

- **檔案路徑**：`store/automation/uat_evidence_folders.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：134 行 · 6003 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取個案表，為每個模組、個案同輪次建立資料夾，並放入空白證據說明檔。

> **程式碼內註解（Docstring）**：
> 按測試編號自動建立證據資料夾 (covers n300_py_031)
> 
> 讀取個案表，為每個模組、個案同輪次建立資料夾，並放入空白證據說明檔。
> 
> Input :
>     --cases      個案表，欄位：Case ID，可加 Module、Title（必填）
>     --round      輪次（預設 R1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence 資料夾：輪次 / 模組 / 個案編號，每個有一份證據說明.txt；重複執行只會補建
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_folders.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID，可加 Module、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `note.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID，可加 Module、Title（必填） |
| `--round` | `R1` | 輪次 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def run(a)`（第 98 行）
- 函式 `def main()`（第 117 行）

## 執行方式
```powershell
python store/automation/uat_evidence_folders.py --cases <值> --round <值>
```
