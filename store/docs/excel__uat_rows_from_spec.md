# 由欄位規格表自動產生合規測試列

- **檔案路徑**：`store/excel/uat_rows_from_spec.py`
- **分類**：📊 Excel / 對數
- **規模**：246 行 · 11675 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取欄位名稱、類型、長度、必填同可選值，產生符合規格嘅匯入檔，並核對每列都通過規則。

> **程式碼內註解（Docstring）**：
> 由欄位規格表自動產生合規測試列 (covers n300_py_022)
> 
> 讀取欄位名稱、類型、長度、必填同可選值，產生符合規格嘅匯入檔，並核對每列都通過規則。
> 
> Input :
>     --spec       欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填）
>     --count      產生幾多列（預設 20）
>     --seed       隨機種子（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Rows.xlsx 工作表 Data，可以直接當匯入檔；產生後會按規格再驗證一次
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rows_from_spec.py --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Min | 可選 | - |
| Max | 可選 | - |
| MaxLen | 可選 | - |
| Required | 可選 | - |
| Values | 可選 | - |
| Unique | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--spec` | `-` | 欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填） |
| `--count` | `20` | 產生幾多列 |
| `--seed` | `1` | 隨機種子 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 102 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 117 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 130 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 135 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 147 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 187 行）
- 函式 `def main()`（第 228 行）

## 執行方式
```powershell
python store/excel/uat_rows_from_spec.py --spec <值> --count <值>
```
