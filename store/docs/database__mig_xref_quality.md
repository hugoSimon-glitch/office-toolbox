# 舊新編號對照表品質檢查

- **檔案路徑**：`store/database/mig_xref_quality.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：219 行 · 10493 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查一個舊編號對多個新編號、漏對應、重複同已停用項目，遷移前先攔截。

> **程式碼內註解（Docstring）**：
> 舊新編號對照表品質檢查 (covers n300_py_067)
> 
> 檢查一個舊編號對多個新編號、漏對應、重複同已停用項目，遷移前先攔截。
> 
> Input :
>     --xref       對照表，欄位：Old ID、New ID（必填）
>     --old        舊系統編號清單，欄位：ID，可加 Status
>     --new        新系統編號清單，欄位：ID，可加 Status
>     --inactive   視為停用嘅狀態（預設 Inactive;Blocked;停用;凍結）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Xref_Quality.xlsx，工作表：Issues、Merges（多個舊編號合併做一個）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_xref_quality.py --xref xref.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--xref`，必須）
- 對照表，欄位：Old ID、New ID

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old ID | 必填 | - |
| New ID | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--old`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Status | 可選 | 狀態 |

**3. 第一張工作表（名稱任意）**（參數 `--new`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Status | 可選 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Old ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--xref` | `-` | 對照表，欄位：Old ID、New ID（必填） |
| `--old` | `-` | 舊系統編號清單，欄位：ID，可加 Status |
| `--new` | `-` | 新系統編號清單，欄位：ID，可加 Status |
| `--inactive` | `Inactive;Blocked;停用;凍結` | 視為停用嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def many(v)`（第 104 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/database/mig_xref_quality.py --xref <值> --old <值>
```
