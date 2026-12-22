# 參數表改動前後追蹤

- **檔案路徑**：`store/database/param_change_track.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：293 行 · 13249 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較每輪 UAT 前後設定表快照，列出改動欄位、舊值新值同受影響模組。

> **程式碼內註解（Docstring）**：
> 參數表改動前後追蹤 (covers n300_py_103)
> 
> 比較每輪 UAT 前後設定表快照，列出改動欄位、舊值新值同受影響模組。
> 
> Input :
>     --before     改動前設定表快照（Excel 可以有多張工作表）（必填）
>     --after      改動後設定表快照（必填）
>     --id         鍵值欄名，用 ; 分隔（預設 Key）
>     --impact     影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）
>     --round      輪次名稱
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Param_Changes.xlsx，工作表：Changes、By Module
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python param_change_track.py --before before.xlsx --after after.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--before`，必須）
- 每張工作表＝一個設定表；前後工作表名要一樣；鍵值欄用 --keys 指定

**2. 全部工作表（名稱任意）**（參數 `--after`，必須）
- 工作表名同欄名要同改動前一樣

**3. 第一張工作表（名稱任意）**（參數 `--impact`，可選）
- 影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Module | 必填 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--before` | `-` | 改動前設定表快照（Excel 可以有多張工作表）（必填） |
| `--after` | `-` | 改動後設定表快照（必填） |
| `--id` | `Key` | 鍵值欄名，用 ; 分隔 |
| `--impact` | `-` | 影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名） |
| `--round` | `-` | 輪次名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 131 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 136 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 148 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 188 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 194 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 210 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 215 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 229 行）
- 函式 `def main()`（第 273 行）

## 執行方式
```powershell
python store/database/param_change_track.py --before <值> --after <值>
```
