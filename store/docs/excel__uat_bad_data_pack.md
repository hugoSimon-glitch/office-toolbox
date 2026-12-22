# 故意錯誤資料包產生器（負面測試）

- **檔案路徑**：`store/excel/uat_bad_data_pack.py`
- **分類**：📊 Excel / 對數
- **規模**：247 行 · 11503 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由一份正確匯入檔產生多個錯誤版本，例如缺欄、錯日期、負數、超長文字，並附每檔預期錯誤說明。

> **程式碼內註解（Docstring）**：
> 故意錯誤資料包產生器（負面測試） (covers n300_py_018)
> 
> 由一份正確匯入檔產生多個錯誤版本，例如缺欄、錯日期、負數、超長文字，並附每檔預期錯誤說明。
> 
> Input :
>     --good       一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填）
>     --required   必填欄位，用 ; 分隔（留空就用冇空白嘅欄位）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Bad_Data 資料夾，每個檔案只有一種錯誤，另有 00_Manifest.xlsx 說明預期錯誤
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_bad_data_pack.py --good good.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--good`，必須）
- 一份可以成功匯入嘅正確檔案，欄位不限；必填欄用 --required 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `x.to_csv()` 輸出報表或檔案
- `x.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--good` | `-` | 一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填） |
| `--required` | `-` | 必填欄位，用 ; 分隔（留空就用冇空白嘅欄位） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 131 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 136 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 148 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 188 行）
- 函式 `def main()`（第 230 行）

## 執行方式
```powershell
python store/excel/uat_bad_data_pack.py --good <值> --required <值>
```
