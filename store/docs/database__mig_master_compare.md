# 主檔遷移逐欄核對報告

- **檔案路徑**：`store/database/mig_master_compare.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：279 行 · 12725 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用舊新編號對照表核對客戶、供應商同產品每一欄，分開缺失、多出同值唔同。

> **程式碼內註解（Docstring）**：
> 主檔遷移逐欄核對報告 (covers n300_py_062)
> 
> 用舊新編號對照表核對客戶、供應商同產品每一欄，分開缺失、多出同值唔同。
> 
> Input :
>     --old        舊系統主檔表（必填）
>     --new        新系統主檔表（必填）
>     --id         編號欄名（預設 ID）
>     --xref       編號對照表，欄位：Old ID、New ID（編號冇改就留空）
>     --ignore     唔比較嘅欄位，用 ; 分隔
>     --tol        數字容忍差額（預設 0）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Master_Compare.xlsx，工作表：Summary、Differences、Missing、Extra
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_master_compare.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- 其他欄逐欄比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣；唔同就用欄位對照表或者 --map

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**3. 第一張工作表（名稱任意）**（參數 `--xref`，可選）
- 編號對照表，欄位：Old ID、New ID（編號冇改就留空）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old ID | 必填 | - |
| New ID | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Old ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--old` | `-` | 舊系統主檔表（必填） |
| `--new` | `-` | 新系統主檔表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--xref` | `-` | 編號對照表，欄位：Old ID、New ID（編號冇改就留空） |
| `--ignore` | `-` | 唔比較嘅欄位，用 ; 分隔 |
| `--tol` | `0` | 數字容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 132 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 137 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 149 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 189 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 195 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 211 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 216 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 230 行）
- 函式 `def main()`（第 258 行）

## 執行方式
```powershell
python store/database/mig_master_compare.py --old <值> --new <值>
```
