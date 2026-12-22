# 介面檔固定長度格式驗證器

- **檔案路徑**：`store/automation/iface_fixed_width.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：270 行 · 12457 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按欄位起點、長度同類型規格檢查固定長度文字檔，列出列號、欄位同錯誤原因。

> **程式碼內註解（Docstring）**：
> 介面檔固定長度格式驗證器 (covers n300_py_079)
> 
> 按欄位起點、長度同類型規格檢查固定長度文字檔，列出列號、欄位同錯誤原因。
> 
> Input :
>     --file       固定長度文字檔（必填）
>     --spec       規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填）
>     --length     每列總長度（留空就用規格最尾位置）
>     --prefix     只檢查以呢啲字開頭嘅列，例如 D
>     --encoding   檔案編碼，例如 utf-8、big5、cp950（預設 utf-8）
>     --bytes      按 byte 計位置（主機或銀行檔常用）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Fixed_Width_Check.xlsx，工作表：Errors、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_fixed_width.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- 固定長度文字檔；欄位位置由規格表決定

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Start | 必填 | - |
| Length | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| Format | 可選 | - |
| Values | 可選 | - |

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 固定長度文字檔（必填） |
| `--spec` | `-` | 規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填） |
| `--length` | `-` | 每列總長度（留空就用規格最尾位置） |
| `--prefix` | `-` | 只檢查以呢啲字開頭嘅列，例如 D |
| `--encoding` | `utf-8` | 檔案編碼，例如 utf-8、big5、cp950 |
| `--bytes` | `-` | 按 byte 計位置（主機或銀行檔常用） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 119 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 124 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 136 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 176 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 182 行）
- 函式 `def main()`（第 249 行）

## 執行方式
```powershell
python store/automation/iface_fixed_width.py --file <值> --spec <值>
```
