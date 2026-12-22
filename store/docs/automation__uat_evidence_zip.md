# 證據包按模組壓縮與目錄產生

- **檔案路徑**：`store/automation/uat_evidence_zip.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：145 行 · 6158 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將證據按模組及輪次壓縮，附目錄清單同檔案數，超出指定大小自動分包。

> **程式碼內註解（Docstring）**：
> 證據包按模組壓縮與目錄產生 (covers n300_py_045)
> 
> 將證據按模組及輪次壓縮，附目錄清單同檔案數，超出指定大小自動分包。
> 
> Input :
>     --folder     證據資料夾，第一層子資料夾當作模組（必填）
>     --max-mb     每個 ZIP 最多幾多 MB（以原檔大小計）（預設 20）
>     --round      輪次（預設 R1）
> Output:
>     UAT_Evidence_Zip 資料夾，每個模組一個或多個 ZIP，另有 Index.xlsx
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_zip.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾，第一層子資料夾＝模組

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾，第一層子資料夾當作模組（必填） |
| `--max-mb` | `20` | 每個 ZIP 最多幾多 MB（以原檔大小計） |
| `--round` | `R1` | 輪次 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def files(folder)`（第 33 行）
- 函式 `def out_path(out, src, name)`（第 44 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 56 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 96 行）
- 函式 `def main()`（第 129 行）

## 執行方式
```powershell
python store/automation/uat_evidence_zip.py --folder <值> --max-mb <值>
```
