# API UAT 個案批量執行器

- **檔案路徑**：`store/web/api_uat_runner.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：241 行 · 11505 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Excel 讀取測試網址、方法、內容同預期結果，只容許已列明測試網域，輸出通過或失敗。

> **程式碼內註解（Docstring）**：
> API UAT 個案批量執行器 (covers n300_py_083)
> 
> 由 Excel 讀取測試網址、方法、內容同預期結果，只容許已列明測試網域，輸出通過或失敗。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填）
>     --hosts      容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填）
>     --timeout    每個請求最多等幾多秒（預設 30）
>     --send       真正發送（唔填就只檢查個案表同網域）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     API_UAT_Results.xlsx；Token 請放環境變數 UAT_API_TOKEN，唔會寫入報告
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python api_uat_runner.py --cases cases.xlsx --hosts hosts
> 
> Dependencies: pandas, openpyxl, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Method | 必填 | - |
| URL | 必填 | - |
| Expected Status | 必填 | - |
| Body | 可選 | - |
| Contains | 可選 | - |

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
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填） |
| `--hosts` | `-` | 容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填） |
| `--timeout` | `30` | 每個請求最多等幾多秒 |
| `--send` | `-` | 真正發送（唔填就只檢查個案表同網域） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 175 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 181 行）
- 函式 `def main()`（第 222 行）

## 執行方式
```powershell
python store/web/api_uat_runner.py --cases <值> --hosts <值>
```
