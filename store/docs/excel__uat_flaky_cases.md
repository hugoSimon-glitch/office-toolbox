# 個案反覆結果 (Flaky) 偵測

- **檔案路徑**：`store/excel/uat_flaky_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：210 行 · 10017 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出相同版本下時而通過時而失敗嘅個案，列出結果次序、環境同測試員。

> **程式碼內註解（Docstring）**：
> 個案反覆結果 (Flaky) 偵測 (covers n300_py_040)
> 
> 搵出相同版本下時而通過時而失敗嘅個案，列出結果次序、環境同測試員。
> 
> Input :
>     --log        執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester（必填）
>     --passed     當作通過（預設 Pass;Passed;通過）
>     --failed     當作失敗（預設 Fail;Failed;失敗）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Flaky.xlsx，列出同一版本下結果反覆嘅個案同次序
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_flaky_cases.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 必填 | 日期 |
| Version | 可選 | 版本 |
| Environment | 可選 | - |
| Tester | 可選 | 測試員、Tested By |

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester（必填） |
| `--passed` | `Pass;Passed;通過` | 當作通過 |
| `--failed` | `Fail;Failed;失敗` | 當作失敗 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def day(series)`（第 104 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 117 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 134 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_flaky_cases.py --log <值> --passed <值>
```
