# 測試資料用量登記與防重用工具

- **檔案路徑**：`store/database/uat_data_registry.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：151 行 · 7099 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 SQLite 記錄測試編號、使用人同個案，避免兩個測試員用同一張發票或訂單。

> **程式碼內註解（Docstring）**：
> 測試資料用量登記與防重用工具 (covers n300_py_024)
> 
> 用 SQLite 記錄測試編號、使用人同個案，避免兩個測試員用同一張發票或訂單。
> 
> Input :
>     --db         登記資料庫（SQLite），會重複使用同一個檔案（預設 uat_data.db）
>     --action     list 查詢、claim 領取、release 歸還（預設 list）
>     --keys       測試資料編號，用 ; 分隔
>     --user       使用人
>     --case       個案編號
> Output:
>     claim / release 會更新資料庫；list 輸出 UAT_Data_Usage.xlsx
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_data_registry.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，可選）
- SQLite 登記資料庫，第一次用會自動建立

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `uat_data.db` | 登記資料庫（SQLite），會重複使用同一個檔案 |
| `--action` | `list` | list 查詢、claim 領取、release 歸還 |
| `--keys` | `-` | 測試資料編號，用 ; 分隔 |
| `--user` | `-` | 使用人 |
| `--case` | `-` | 個案編號 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 31 行）
- 函式 `def txt(v)`（第 36 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 45 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 50 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 62 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 102 行）
- 函式 `def main()`（第 136 行）

## 執行方式
```powershell
python store/database/uat_data_registry.py --db <值> --action <值>
```
