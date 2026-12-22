# Excel 問卷回收彙總與漏填檢查

- **檔案路徑**：`store/excel/excel_form_collect.py`
- **分類**：📊 Excel / 對數
- **規模**：236 行 · 11484 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由多份相同格式問卷抽取答案，合併成總表並列出未交、漏填同答案超出選項。

> **程式碼內註解（Docstring）**：
> Excel 問卷回收彙總與漏填檢查 (covers n300_py_133)
> 
> 由多份相同格式問卷抽取答案，合併成總表並列出未交、漏填同答案超出選項。
> 
> Input :
>     --folder     收返嚟嘅問卷資料夾（xlsx / xlsm）（必填）
>     --spec       題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）（必填）
>     --people     應交名單，欄位：Name（用嚟核對檔名或者姓名題）
>     --name-q     邊條題目係姓名（留空就用檔名）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Form_Results.xlsx，工作表：Answers、Issues、Not Returned、Counts
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_form_collect.py --folder folder --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 問卷 Excel 資料夾；工作表名同儲存格由題目表嘅 Sheet、Cell 決定（冇填 Sheet 就用第一張）

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Question | 必填 | - |
| Cell | 必填 | - |
| Sheet | 可選 | - |
| Required | 可選 | - |
| Options | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--people`，可選）
- 應交名單，欄位：Name（用嚟核對檔名或者姓名題）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |

**唔同名點算**：欄名唔同：填 --map，例如 Question=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 收返嚟嘅問卷資料夾（xlsx / xlsm）（必填） |
| `--spec` | `-` | 題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）（必填） |
| `--people` | `-` | 應交名單，欄位：Name（用嚟核對檔名或者姓名題） |
| `--name-q` | `-` | 邊條題目係姓名（留空就用檔名） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 107 行）
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 170 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 217 行）

## 執行方式
```powershell
python store/excel/excel_form_collect.py --folder <值> --spec <值>
```
