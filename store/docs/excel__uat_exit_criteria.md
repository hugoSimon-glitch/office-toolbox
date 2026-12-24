# UAT 完成準則 (Exit Criteria) 評估

- **檔案路徑**：`store/excel/uat_exit_criteria.py`
- **分類**：📊 Excel / 對數
- **規模**：269 行 · 14024 bytes · 更新時間 `2026-12-24 18:28`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定門檻檢查執行率、通過率同嚴重缺陷，逐項顯示符合或未符合同證據位置。

> **程式碼內註解（Docstring）**：
> UAT 完成準則 (Exit Criteria) 評估 (covers n300_py_107)
> 
> 按設定門檻檢查執行率、通過率同嚴重缺陷，逐項顯示符合或未符合同證據位置。
> 
> Input :
>     --cases      執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence、Round（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status（必填）
>     --round      只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）
>     --min-exec   最低執行率（百分比）（預設 100）
>     --min-pass   最低通過率（通過 ÷ 已執行，百分比）（預設 95）
>     --max-critical 最多幾多張未關閉 Critical（預設 0）
>     --max-high   最多幾多張未關閉 High（預設 0）
>     --max-medium 最多幾多張未關閉 Medium（預設 10）
>     --must       必須全部通過嘅優先級（預設 P1;Must;必測;High）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Exit_Criteria.xlsx，工作表：Criteria、Open Items、By Module
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_exit_criteria.py --cases cases.xlsx --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence、Round；有 Round 就每個個案只計最新一輪，或者用 --round 揀

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Priority | 可選 | 優先級、優先次序 |
| Module | 可選 | 模組、功能模組 |
| Evidence | 可選 | - |
| Round | 可選 | 輪次、Cycle |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Severity、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence、Round（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status（必填） |
| `--round` | `-` | 只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計） |
| `--min-exec` | `100` | 最低執行率（百分比） |
| `--min-pass` | `95` | 最低通過率（通過 ÷ 已執行，百分比） |
| `--max-critical` | `0` | 最多幾多張未關閉 Critical |
| `--max-high` | `0` | 最多幾多張未關閉 High |
| `--max-medium` | `10` | 最多幾多張未關閉 Medium |
| `--must` | `P1;Must;必測;High` | 必須全部通過嘅優先級 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 49 行）
- 函式 `def txt(v)`（第 54 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 63 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 106 行）
- 函式 `def many(v)`（第 110 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def verdict(v)`（第 167 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def is_closed(v)`（第 179 行）
- 函式 `def severity(v)`（第 183 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def pick_round(df, want)`（第 192 行） — 回傳（要計嘅個案, 說明）。同 UAT 主頁一樣：揀咗輪次就只計嗰輪，否則每個個案只計最新一輪。
- 函式 `def run(a)`（第 210 行）
- 函式 `def main()`（第 245 行）

## 執行方式
```powershell
python store/excel/uat_exit_criteria.py --cases <值> --defects <值>
```
