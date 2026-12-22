# 測試環境開工前健康檢查

- **檔案路徑**：`store/web/uat_env_health.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：202 行 · 9846 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按清單檢查 UAT 網址能否連線、狀態碼、回應時間同頁面版本字眼，輸出可以開始或需跟進。

> **程式碼內註解（Docstring）**：
> 測試環境開工前健康檢查 (covers n300_py_043)
> 
> 按清單檢查 UAT 網址能否連線、狀態碼、回應時間同頁面版本字眼，輸出可以開始或需跟進。
> 
> Input :
>     --urls       網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）（必填）
>     --timeout    每個網址最多等幾多秒（預設 15）
>     --slow       幾多秒當作慢（預設 5）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Env_Health.xlsx，只會用 GET 讀取網頁，唔會登入或者提交資料
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_env_health.py --urls urls.xlsx
> 
> Dependencies: pandas, openpyxl, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--urls`，必須）
- 網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| URL | 必填 | - |
| Expected Status | 可選 | - |
| Contains | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Name=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--urls` | `-` | 網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）（必填） |
| `--timeout` | `15` | 每個網址最多等幾多秒 |
| `--slow` | `5` | 幾多秒當作慢 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 114 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 154 行）
- 函式 `def main()`（第 184 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/uat_env_health.py --urls <值> --timeout <值>
```
