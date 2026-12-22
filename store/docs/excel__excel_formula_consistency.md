# Excel 同列公式一致性檢查

- **檔案路徑**：`store/excel/excel_formula_consistency.py`
- **分類**：📊 Excel / 對數
- **規模**：170 行 · 7477 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將公式轉成相對位置格式，搵出同一欄入面突然唔同或者被數值覆蓋嘅儲存格。

> **程式碼內註解（Docstring）**：
> Excel 同列公式一致性檢查 (covers n300_py_130)
> 
> 將公式轉成相對位置格式，搵出同一欄入面突然唔同或者被數值覆蓋嘅儲存格。
> 
> Input :
>     --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
>     --min        同一欄最少要有幾多條公式先檢查（預設 4）
> Output:
>     Formula_Consistency.xlsx，列出同一欄入面突然唔同或者被數值覆蓋嘅儲存格；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_formula_consistency.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何有公式嘅 Excel，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Excel 檔（xlsx / xlsm）（必填） |
| `--min` | `4` | 同一欄最少要有幾多條公式先檢查 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def txt(v)`（第 34 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def out_path(out, src, name)`（第 43 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 55 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 95 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 100 行）
- 函式 `def main()`（第 155 行）

## 執行方式
```powershell
python store/excel/excel_formula_consistency.py --file <值> --min <值>
```
