# 遷移抽樣核對表產生器

- **檔案路徑**：`store/database/mig_sample_sheet.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：297 行 · 13290 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按金額、類型同特殊狀態分層抽樣，產生附舊新值並排同簽核欄嘅人手核對表。

> **程式碼內註解（Docstring）**：
> 遷移抽樣核對表產生器 (covers n300_py_073)
> 
> 按金額、類型同特殊狀態分層抽樣，產生附舊新值並排同簽核欄嘅人手核對表。
> 
> Input :
>     --old        舊系統資料表（必填）
>     --new        新系統資料表（必填）
>     --id         編號欄名（預設 ID）
>     --amount-col 金額欄名（預設 Amount）
>     --type-col   類型欄名（按類型分層）
>     --status-col 狀態欄名
>     --special    必抽狀態，用 ; 分隔，例如 Blocked;On-Hold
>     --count      抽樣數量（預設 30）
>     --seed       隨機種子（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Migration_Sample.xlsx，工作表：Check Sheet（舊新值並排同簽核欄）、Sample（抽中原因）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_sample_sheet.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |
| Amount | 可選 | `--amount-col` |
| （你用 --type-col 填嘅欄名） | 可選 | `--type-col` |
| （你用 --status-col 填嘅欄名） | 可選 | `--status-col` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統資料表（必填） |
| `--new` | `-` | 新系統資料表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--amount-col` | `Amount` | 金額欄名 |
| `--type-col` | `-` | 類型欄名（按類型分層） |
| `--status-col` | `-` | 狀態欄名 |
| `--special` | `-` | 必抽狀態，用 ; 分隔，例如 Blocked;On-Hold |
| `--count` | `30` | 抽樣數量 |
| `--seed` | `1` | 隨機種子 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 50 行）
- 函式 `def txt(v)`（第 55 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 64 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 122 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 135 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 140 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 152 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 192 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 198 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 214 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 219 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 233 行）
- 函式 `def main()`（第 273 行）

## 執行方式
```powershell
python store/database/mig_sample_sheet.py --old <值> --new <值>
```
