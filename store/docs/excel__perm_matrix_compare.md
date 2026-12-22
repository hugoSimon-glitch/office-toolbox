# 角色權限矩陣與系統匯出比較

- **檔案路徑**：`store/excel/perm_matrix_compare.py`
- **分類**：📊 Excel / 對數
- **規模**：197 行 · 9843 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較已批核權限矩陣同系統角色匯出，列出多咗、少咗同未定義權限。

> **程式碼內註解（Docstring）**：
> 角色權限矩陣與系統匯出比較 (covers n300_py_091)
> 
> 比較已批核權限矩陣同系統角色匯出，列出多咗、少咗同未定義權限。
> 
> Input :
>     --matrix     已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y（必填）
>     --system     系統角色匯出表，欄位：Role、Permission（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Permission_Compare.xlsx，工作表：Differences、By Role
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python perm_matrix_compare.py --matrix matrix.xlsx --system system.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--matrix`，必須）
- 已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Permission | 必填 | 權限 |
| Role | 可選 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--system`，必須）
- 系統角色匯出表，欄位：Role、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Permission | 必填 | 權限 |

**唔同名點算**：欄名唔同：填 --map，例如 Permission=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--matrix` | `-` | 已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y（必填） |
| `--system` | `-` | 系統角色匯出表，欄位：Role、Permission（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 180 行）

## 執行方式
```powershell
python store/excel/perm_matrix_compare.py --matrix <值> --system <值>
```
