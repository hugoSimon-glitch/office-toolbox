# UAT 每日狀態報告產生器

- **檔案路徑**：`store/word/uat_daily_report.py`
- **分類**：📝 Word / 文件
- **規模**：266 行 · 12272 bytes · 更新時間 `2026-12-24 18:28`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由執行表同缺陷表產生一頁 Word 日報，包括完成率、通過率、阻塞事項同明日計劃。

> **程式碼內註解（Docstring）**：
> UAT 每日狀態報告產生器 (covers n300_py_106)
> 
> 由執行表同缺陷表產生一頁 Word 日報，包括完成率、通過率、阻塞事項同明日計劃。
> 
> Input :
>     --cases      執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark、Round（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created
>     --round      只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）
>     --date       報告日期（留空就係今日）
>     --plan       明日計劃，多項用 ; 分隔
>     --project    項目名稱（預設 UAT）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Daily_日期.docx，一頁式日報
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_daily_report.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark、Round；有 Round 就每個個案只計最新一輪，或者用 --round 揀

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 可選 | 日期 |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |
| Remark | 可選 | - |
| Round | 可選 | 輪次、Cycle |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，可選）
- 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |
| Owner | 可選 | 負責人、Assignee |
| Created | 可選 | 開單日期、Created Date |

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
| `--cases` | `-` | 執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark、Round（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created |
| `--round` | `-` | 只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計） |
| `--date` | `-` | 報告日期（留空就係今日） |
| `--plan` | `-` | 明日計劃，多項用 ; 分隔 |
| `--project` | `UAT` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 48 行）
- 函式 `def txt(v)`（第 53 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 62 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 105 行）
- 函式 `def day(series)`（第 109 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 122 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 127 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 139 行） — 報告用文字：日期只顯示日子。
- 函式 `def verdict(v)`（第 144 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def is_closed(v)`（第 156 行）
- 函式 `def severity(v)`（第 160 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def add_table(doc, head, rows)`（第 169 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def pick_round(df, want)`（第 182 行） — 回傳（要計嘅個案, 說明）。同 UAT 主頁一樣：揀咗輪次就只計嗰輪，否則每個個案只計最新一輪。
- 函式 `def run(a)`（第 200 行）
- 函式 `def main()`（第 245 行）

## 執行方式
```powershell
python store/word/uat_daily_report.py --cases <值> --defects <值>
```
