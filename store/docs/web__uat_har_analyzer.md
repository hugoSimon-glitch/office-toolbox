# 瀏覽器 HAR 檔慢請求與錯誤分析

- **檔案路徑**：`store/web/uat_har_analyzer.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：127 行 · 6244 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取瀏覽器匯出嘅 HAR 檔，列出錯誤狀態碼、最慢請求同大檔案，並自動遮住登入資料。

> **程式碼內註解（Docstring）**：
> 瀏覽器 HAR 檔慢請求與錯誤分析 (covers n300_py_041)
> 
> 讀取瀏覽器匯出嘅 HAR 檔，列出錯誤狀態碼、最慢請求同大檔案，並自動遮住登入資料。
> 
> Input :
>     --har        瀏覽器匯出嘅 HAR 檔（必填）
>     --slow       幾多秒當作慢（預設 2）
>     --big        幾多 MB 當作大檔案（預設 1）
> Output:
>     UAT_HAR.xlsx，工作表：Summary、Requests；網址參數值會遮住，唔會讀取 Cookie 或內容
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_har_analyzer.py --har har.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--har`，必須）
- 瀏覽器匯出嘅 HAR 檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--har` | `-` | 瀏覽器匯出嘅 HAR 檔（必填） |
| `--slow` | `2` | 幾多秒當作慢 |
| `--big` | `1` | 幾多 MB 當作大檔案 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 111 行）

## 執行方式
```powershell
python store/web/uat_har_analyzer.py --har <值> --slow <值>
```
