# 版本說明與缺陷清單交叉核對

- **檔案路徑**：`store/word/defect_release_note_check.py`
- **分類**：📝 Word / 文件
- **規模**：201 行 · 10166 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Word 版本說明抽取缺陷編號，對照清單搵出漏寫、狀態未修復或者多寫項目。

> **程式碼內註解（Docstring）**：
> 版本說明與缺陷清單交叉核對 (covers n300_py_055)
> 
> 由 Word 版本說明抽取缺陷編號，對照清單搵出漏寫、狀態未修復或者多寫項目。
> 
> Input :
>     --doc        Word 版本說明檔 (.docx)（必填）
>     --defects    缺陷表，欄位：Defect ID、Version、Status，可加 Title（必填）
>     --version    今次交付版本（必填）
>     --pattern    缺陷編號格式（正規表示式）（預設 [A-Z][A-Z0-9]*-\d+）
>     --fixed      視為已修復（預設 Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Release_Note_Check.xlsx，列出漏寫、未修復但已寫入同清單冇嘅編號
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_release_note_check.py --doc doc.xlsx --defects defects.xlsx --version version
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--doc`，必須）
- Word 版本說明檔 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Version、Status，可加 Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Version | 必填 | 版本 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--doc` | `-` | Word 版本說明檔 (.docx)（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Version、Status，可加 Title（必填） |
| `--version` | `-` | 今次交付版本（必填） |
| `--pattern` | `[A-Z][A-Z0-9]*-\d+` | 缺陷編號格式（正規表示式） |
| `--fixed` | `Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉` | 視為已修復 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 181 行）

## 執行方式
```powershell
python store/word/defect_release_note_check.py --doc <值> --defects <值>
```
