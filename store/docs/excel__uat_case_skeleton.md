# 需求清單自動展開成 UAT 測試個案骨架

- **檔案路徑**：`store/excel/uat_case_skeleton.py`
- **分類**：📊 Excel / 對數
- **規模**：184 行 · 9109 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取需求表（編號、描述、角色），每條需求產生正常、錯誤、邊界三類個案列，輸出可直接填寫嘅測試個案表。

> **程式碼內註解（Docstring）**：
> 需求清單自動展開成 UAT 測試個案骨架 (covers n300_py_001)
> 
> 讀取需求表（編號、描述、角色），每條需求產生正常、錯誤、邊界三類個案列，輸出可直接填寫嘅測試個案表。
> 
> Input :
>     --req        需求表，欄位：ID、Description，可加 Role、Module（必填）
>     --prefix     個案編號字首（預設 TC）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Cases.xlsx，每條需求有正常、錯誤、邊界三個待補充個案，執行欄留空
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_case_skeleton.py --req req.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--req`，必須）
- 需求表，欄位：ID、Description，可加 Role、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Description | 必填 | 描述、內容、說明 |
| Role | 可選 | 角色 |
| Module | 可選 | 模組、功能模組 |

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--req` | `-` | 需求表，欄位：ID、Description，可加 Role、Module（必填） |
| `--prefix` | `TC` | 個案編號字首 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 98 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 110 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 150 行）
- 函式 `def main()`（第 167 行）

## 執行方式
```powershell
python store/excel/uat_case_skeleton.py --req <值> --prefix <值>
```
