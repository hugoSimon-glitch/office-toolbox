# 測試執行紀錄由 CSV 匯入主表

- **檔案路徑**：`store/excel/uat_merge_results.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 10197 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
收集各測試員交回嘅結果檔，按個案同輪次更新主表，有衝突就列出而唔會直接覆蓋。

> **程式碼內註解（Docstring）**：
> 測試執行紀錄由 CSV 匯入主表 (covers n300_py_038)
> 
> 收集各測試員交回嘅結果檔，按個案同輪次更新主表，有衝突就列出而唔會直接覆蓋。
> 
> Input :
>     --master     個案主表，欄位：Case ID、Round、Result，可加 Tester、Actual、Date（必填）
>     --folder     測試員交回嘅結果檔資料夾（Excel / CSV，欄位同主表一樣）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Results_Merged.xlsx，工作表：Master、Updates、Conflicts、Unknown；有衝突就唔會更新
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_merge_results.py --master master.xlsx --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Round | 必填 | 輪次、Cycle |
| Result | 必填 | 結果、測試結果 |
| Tester | 可選 | 測試員、Tested By |
| Actual | 可選 | 實際結果、Actual Result |
| Date | 可選 | 日期 |

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 測試員交回嘅結果檔資料夾（包括子資料夾）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Round | 必填 | 輪次、Cycle |
| Result | 必填 | 結果、測試結果 |
| Tester | 可選 | 測試員、Tested By |
| Actual | 可選 | 實際結果、Actual Result |
| Date | 可選 | 日期 |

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--master` | `-` | 個案主表，欄位：Case ID、Round、Result，可加 Tester、Actual、Date（必填） |
| `--folder` | `-` | 測試員交回嘅結果檔資料夾（Excel / CSV，欄位同主表一樣）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 98 行）
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 194 行）

## 執行方式
```powershell
python store/excel/uat_merge_results.py --master <值> --folder <值>
```
