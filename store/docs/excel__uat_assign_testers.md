# 按測試員能力與時間自動分派個案

- **檔案路徑**：`store/excel/uat_assign_testers.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 10343 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入測試員可用時數、熟悉模組同個案估時，平均分派並標示超出負荷嘅人。

> **程式碼內註解（Docstring）**：
> 按測試員能力與時間自動分派個案 (covers n300_py_010)
> 
> 輸入測試員可用時數、熟悉模組同個案估時，平均分派並標示超出負荷嘅人。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Hours，可加 Module、Priority（必填）
>     --testers    測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Assignment.xlsx，工作表：Assignment、Load
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_assign_testers.py --cases cases.xlsx --testers testers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Hours，可加 Module、Priority

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Hours | 必填 | 時數、工時 |
| Module | 可選 | 模組、功能模組 |
| Priority | 可選 | 優先級、優先次序 |

**2. 第一張工作表（名稱任意）**（參數 `--testers`，必須）
- 測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Hours | 必填 | 時數、工時 |
| Module | 可選 | 模組、功能模組 |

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Hours，可加 Module、Priority（必填） |
| `--testers` | `-` | 測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 98 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 113 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_assign_testers.py --cases <值> --testers <值>
```
