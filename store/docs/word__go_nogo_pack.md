# Go / No-Go 決策資料包

- **檔案路徑**：`store/word/go_nogo_pack.py`
- **分類**：📝 Word / 文件
- **規模**：224 行 · 10781 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整合完成準則、未關閉缺陷、遷移差異同風險，產生 Word 決策摘要，建議由負責人填寫。

> **程式碼內註解（Docstring）**：
> Go / No-Go 決策資料包 (covers n300_py_113)
> 
> 整合完成準則、未關閉缺陷、遷移差異同風險，產生 Word 決策摘要，建議由負責人填寫。
> 
> Input :
>     --criteria   完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround
>     --migration  遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）
>     --risks      風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner
>     --project    項目名稱（預設 項目）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Go_NoGo.docx，列出事實同未符合項；決定同簽署由負責人填寫
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python go_nogo_pack.py --criteria criteria.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--criteria`，必須）
- 完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 準則 | 必填 | - |
| 門檻 | 必填 | - |
| 實際 | 必填 | - |
| 結果 | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，可選）
- 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |
| Workaround | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--migration`，可選）
- 遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 資料表 | 必填 | - |
| 結果 | 必填 | - |

**4. 第一張工作表（名稱任意）**（參數 `--risks`，可選）
- 風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Risk | 必填 | - |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Mitigation | 可選 | - |
| Owner | 可選 | 負責人、Assignee |

**唔同名點算**：欄名唔同：填 --map，例如 準則=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--criteria` | `-` | 完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround |
| `--migration` | `-` | 遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出） |
| `--risks` | `-` | 風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner |
| `--project` | `項目` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 134 行） — 報告用文字：日期只顯示日子。
- 函式 `def is_closed(v)`（第 139 行）
- 函式 `def severity(v)`（第 143 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def add_table(doc, head, rows)`（第 152 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/word/go_nogo_pack.py --criteria <值> --defects <值>
```
