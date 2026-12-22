# Excel 批次填表機（一列資料一份表）

- **檔案路徑**：`store/excel/excel_batch_fill.py`
- **分類**：📊 Excel / 對數
- **規模**：202 行 · 9058 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取名單同欄位位置對照表，將每列填入指定 Excel 範本並按編號另存。

> **程式碼內註解（Docstring）**：
> Excel 批次填表機（一列資料一份表） (covers n300_py_132)
> 
> 讀取名單同欄位位置對照表，將每列填入指定 Excel 範本並按編號另存。
> 
> Input :
>     --data       資料表，每列填一份表（必填）
>     --template   Excel 範本檔（xlsx / xlsm）（必填）
>     --cells      位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填）
>     --name-col   用邊一欄做檔名（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Filled_Forms 資料夾，每列一份；保留範本格式同公式
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_batch_fill.py --data data.xlsx --template template.xlsx --cells cells.xlsx --name-col name-col.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 每列填一份；其他欄名要同位置對照表嘅 Field 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --name-col 填嘅欄名） | 必填 | `--name-col` |

**2. 唔係工作表**（參數 `--template`，必須）
- Excel 範本；工作表名要同位置對照表嘅 Sheet 一樣（冇填就用第一張）

**3. 第一張工作表（名稱任意）**（參數 `--cells`，必須）
- 位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Cell | 必填 | - |
| Sheet | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 資料表，每列填一份表（必填） |
| `--template` | `-` | Excel 範本檔（xlsx / xlsm）（必填） |
| `--cells` | `-` | 位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填） |
| `--name-col` | `-` | 用邊一欄做檔名（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def to_num(v)`（第 130 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 136 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 141 行）
- 函式 `def main()`（第 183 行）

## 執行方式
```powershell
python store/excel/excel_batch_fill.py --data <值> --template <值>
```
