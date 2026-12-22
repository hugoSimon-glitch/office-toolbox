# UAT 簽收 Word 批量填寫

- **檔案路徑**：`store/word/signoff_word_fill.py`
- **分類**：📝 Word / 文件
- **規模**：214 行 · 9124 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將各部門測試結果、已知問題同範圍填入統一簽收範本，輸出待簽文件。

> **程式碼內註解（Docstring）**：
> UAT 簽收 Word 批量填寫 (covers n300_py_112)
> 
> 將各部門測試結果、已知問題同範圍填入統一簽收範本，輸出待簽文件。
> 
> Input :
>     --data       簽收資料表，每列一份文件，欄名對應範本變數（必填）
>     --template   Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式）
>     --name-col   用邊一欄做檔名（預設 Module）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Signoff 資料夾，每列一份 docx；簽署人同日期會留空俾人簽
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python signoff_word_fill.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 每列一份文件；其他欄名要同範本 {{欄名}} 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | `--name-col` |

**2. 唔係工作表**（參數 `--template`，可選）
- Word 範本；留空就用內置格式

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 簽收資料表，每列一份文件，欄名對應範本變數（必填） |
| `--template` | `-` | Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式） |
| `--name-col` | `Module` | 用邊一欄做檔名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 114 行） — 報告用文字：日期只顯示日子。
- 函式 `def add_table(doc, head, rows)`（第 119 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 132 行）
- 函式 `def main()`（第 196 行）

## 執行方式
```powershell
python store/word/signoff_word_fill.py --data <值> --template <值>
```
