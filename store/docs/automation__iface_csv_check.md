# CSV 介面檔規格驗證器

- **檔案路徑**：`store/automation/iface_csv_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：280 行 · 13564 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查編碼、分隔符、欄數、必填、日期、可選值同結尾控制列，並輸出錯誤明細。

> **程式碼內註解（Docstring）**：
> CSV 介面檔規格驗證器 (covers n300_py_080)
> 
> 檢查編碼、分隔符、欄數、必填、日期、可選值同結尾控制列，並輸出錯誤明細。
> 
> Input :
>     --file       CSV 介面檔（必填）
>     --spec       規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填）
>     --delimiter  分隔符（Tab 請填 tab）（預設 ,）
>     --encoding   預期編碼（預設 utf-8）
>     --trailer    結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額
>     --total-col  用嚟核對控制總額嘅欄名
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     CSV_Interface_Check.xlsx，工作表：Errors、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_csv_check.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- CSV 介面檔；欄名同次序要跟規格表

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| MaxLen | 可選 | - |
| Values | 可選 | - |
| Format | 可選 | - |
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
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `decimal`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | CSV 介面檔（必填） |
| `--spec` | `-` | 規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填） |
| `--delimiter` | `,` | 分隔符（Tab 請填 tab） |
| `--encoding` | `utf-8` | 預期編碼 |
| `--trailer` | `-` | 結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額 |
| `--total-col` | `-` | 用嚟核對控制總額嘅欄名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 49 行）
- 函式 `def txt(v)`（第 54 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 63 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 178 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 184 行）
- 函式 `def main()`（第 259 行）

## 執行方式
```powershell
python store/automation/iface_csv_check.py --file <值> --spec <值>
```
