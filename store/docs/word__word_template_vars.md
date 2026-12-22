# Word 範本變數檢查器

- **檔案路徑**：`store/word/word_template_vars.py`
- **分類**：📝 Word / 文件
- **規模**：208 行 · 10265 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出 Word 範本所有變數標記，對照 Excel 欄名，列出未填、拼錯同多餘變數。

> **程式碼內註解（Docstring）**：
> Word 範本變數檢查器 (covers n300_py_134)
> 
> 搵出 Word 範本所有變數標記，對照 Excel 欄名，列出未填、拼錯同多餘變數。
> 
> Input :
>     --template   Word 範本檔 (.docx)（必填）
>     --data       資料表，用嚟對照欄名
>     --style      變數標記：{{}}、[]、<<>> 或 «»（預設 {{}}）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Template_Vars.xlsx，工作表：Variables、Unused Columns
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_template_vars.py --template template.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--template`，必須）
- Word 範本 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--data`，可選）
- 資料表；欄名要同範本變數一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | Word 範本檔 (.docx)（必填） |
| `--data` | `-` | 資料表，用嚟對照欄名 |
| `--style` | `{{}}` | 變數標記：{{}}、[]、<<>> 或 «» |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 101 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 113 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 153 行）
- 函式 `def main()`（第 190 行）

## 執行方式
```powershell
python store/word/word_template_vars.py --template <值> --data <值>
```
