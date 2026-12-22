# Word 詞彙與公司名稱用字檢查

- **檔案路徑**：`store/word/word_terms_check.py`
- **分類**：📝 Word / 文件
- **規模**：224 行 · 11188 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按用字表搵出錯誤簡稱、舊公司名同中英名稱唔一致，輸出段落位置。

> **程式碼內註解（Docstring）**：
> Word 詞彙與公司名稱用字檢查 (covers n300_py_136)
> 
> 按用字表搵出錯誤簡稱、舊公司名同中英名稱唔一致，輸出段落位置。
> 
> Input :
>     --folder     Word 檔資料夾 (.docx)（必填）
>     --terms      用字表，欄位：Wrong、Correct，可加 Note（必填）
>     --pairs      中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）
>     --case       分大小寫
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Terms_Check.xlsx，列出檔案、段落位置同建議用字；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_terms_check.py --folder folder --terms terms.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 檔資料夾 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--terms`，必須）
- 用字表，欄位：Wrong、Correct，可加 Note

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Wrong | 必填 | - |
| Correct | 必填 | - |
| Note | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--pairs`，可選）
- 中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| English | 必填 | - |
| Chinese | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Wrong=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | Word 檔資料夾 (.docx)（必填） |
| `--terms` | `-` | 用字表，欄位：Wrong、Correct，可加 Note（必填） |
| `--pairs` | `-` | 中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示） |
| `--case` | `-` | 分大小寫 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 205 行）

## 執行方式
```powershell
python store/word/word_terms_check.py --folder <值> --terms <值>
```
