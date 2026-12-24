# 遷移程式拒絕檔原因彙總

- **檔案路徑**：`store/database/mig_reject_summary.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：208 行 · 10209 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
合併多個錯誤檔，按原因、表同欄位歸類，列出每類例子同要處理列數。

> **程式碼內註解（Docstring）**：
> 遷移程式拒絕檔原因彙總 (covers n300_py_070)
> 
> 合併多個錯誤檔，按原因、表同欄位歸類，列出每類例子同要處理列數。
> 
> Input :
>     --folder     拒絕檔資料夾（Excel / CSV，欄位：Reason，可加 Table、Field、ID、Value）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Reject_Summary.xlsx，工作表：Summary（同類原因歸一）、By File、All
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_reject_summary.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 拒絕檔資料夾（包括子資料夾）；冇 Reason 欄嘅檔案會略過

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Reason | 必填 | - |
| Table | 可選 | - |
| Field | 可選 | - |
| ID | 可選 | 編號、Req ID、需求編號、Requirement ID |
| Value | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Reason=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--folder` | `-` | 拒絕檔資料夾（Excel / CSV，欄位：Reason，可加 Table、Field、ID、Value）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 40 行）
- 函式 `def txt(v)`（第 45 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 54 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 97 行）
- 函式 `def out_path(out, src, name)`（第 108 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 120 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 160 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/database/mig_reject_summary.py --folder <值> --map <值>
```
