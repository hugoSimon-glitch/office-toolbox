# UAT 經驗總結報告初稿

- **檔案路徑**：`store/word/uat_lessons_report.py`
- **分類**：📝 Word / 文件
- **規模**：236 行 · 10839 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整合缺陷原因、延誤同問卷意見，產生做得好、要改善同跟進事項初稿。

> **程式碼內註解（Docstring）**：
> UAT 經驗總結報告初稿 (covers n300_py_119)
> 
> 整合缺陷原因、延誤同問卷意見，產生做得好、要改善同跟進事項初稿。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填）
>     --delays     延誤表，欄位：Task、Planned、Actual，可加 Reason
>     --survey     問卷表，欄位：Module、Score，可加 Comment
>     --project    項目名稱（預設 UAT）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Lessons.docx，初稿有數據依據，具體做法由團隊補充
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_lessons_report.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Cause | 必填 | - |
| Severity | 可選 | 嚴重程度 |
| Module | 可選 | 模組、功能模組 |
| Created | 可選 | 開單日期、Created Date |
| Closed | 可選 | 關閉日期、Closed Date |

**2. 第一張工作表（名稱任意）**（參數 `--delays`，可選）
- 延誤表，欄位：Task、Planned、Actual，可加 Reason

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Task | 必填 | - |
| Planned | 必填 | - |
| Actual | 必填 | 實際結果、Actual Result |
| Reason | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--survey`，可選）
- 問卷表，欄位：Module、Score，可加 Comment

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Score | 必填 | - |
| Comment | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填） |
| `--delays` | `-` | 延誤表，欄位：Task、Planned、Actual，可加 Reason |
| `--survey` | `-` | 問卷表，欄位：Module、Score，可加 Comment |
| `--project` | `UAT` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 122 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 135 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 147 行） — 報告用文字：日期只顯示日子。
- 函式 `def add_table(doc, head, rows)`（第 152 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 217 行）

## 執行方式
```powershell
python store/word/uat_lessons_report.py --defects <值> --delays <值>
```
