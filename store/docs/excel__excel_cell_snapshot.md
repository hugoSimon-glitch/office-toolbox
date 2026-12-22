# 多份 Excel 指定範圍快照存檔

- **檔案路徑**：`store/excel/excel_cell_snapshot.py`
- **分類**：📊 Excel / 對數
- **規模**：233 行 · 9635 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定抄低多份工作簿嘅重要格仔，每日加一列，方便追蹤數字幾時改變。

> **程式碼內註解（Docstring）**：
> 多份 Excel 指定範圍快照存檔 (covers n300_py_131)
> 
> 按設定抄低多份工作簿嘅重要格仔，每日加一列，方便追蹤數字幾時改變。
> 
> Input :
>     --cells      設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填）
>     --log        累積紀錄檔，每次執行加一列（預設 Cell_Snapshot_Log.xlsx）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     更新累積紀錄檔（工作表 Log），並顯示同上次比較有邊啲數字改變
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_cell_snapshot.py --cells cells.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cells`，必須）
- 設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Label | 必填 | - |
| File | 必填 | - |
| Sheet | 必填 | - |
| Cell | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Label=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cells` | `-` | 設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填） |
| `--log` | `Cell_Snapshot_Log.xlsx` | 累積紀錄檔，每次執行加一列 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def to_num(v)`（第 132 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 138 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 154 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 216 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`tmp.unlink`），請小心使用。

## 執行方式
```powershell
python store/excel/excel_cell_snapshot.py --cells <值> --log <值>
```
