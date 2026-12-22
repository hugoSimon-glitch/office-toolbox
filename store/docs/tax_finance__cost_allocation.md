# 共用成本分攤計算器

- **檔案路徑**：`store/tax_finance/cost_allocation.py`
- **分類**：💰 稅務 / 財務
- **規模**：242 行 · 11813 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按人數、面積或收入比例分攤成本，處理捨入尾差並輸出分錄草稿。

> **程式碼內註解（Docstring）**：
> 共用成本分攤計算器 (covers n300_py_148)
> 
> 按人數、面積或收入比例分攤成本，處理捨入尾差並輸出分錄草稿。
> 
> Input :
>     --costs      共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填）
>     --drivers    分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Cost_Allocation.xlsx，工作表：Allocation、Matrix、Journal；捨入尾差會處理，總額一定等於原成本
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python cost_allocation.py --costs costs.xlsx --drivers drivers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--costs`，必須）
- 共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Cost | 必填 | - |
| Amount | 必填 | 金額 |
| Driver | 必填 | - |
| Account | 可選 | 科目、科目編號 |
| From Dept | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--drivers`，必須）
- 分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Department | 必填 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Cost=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--costs` | `-` | 共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填） |
| `--drivers` | `-` | 分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 171 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 176 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 190 行）
- 函式 `def main()`（第 225 行）

## 執行方式
```powershell
python store/tax_finance/cost_allocation.py --costs <值> --drivers <值>
```
