# 未清 AR / AP 項目遷移核對

- **檔案路徑**：`store/tax_finance/mig_open_items.py`
- **分類**：💰 稅務 / 財務
- **規模**：291 行 · 13767 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
逐張未清單據比較原額、餘額、到期日同幣別，並核對總額是否等於總帳控制科目。

> **程式碼內註解（Docstring）**：
> 未清 AR / AP 項目遷移核對 (covers n300_py_064)
> 
> 逐張未清單據比較原額、餘額、到期日同幣別，並核對總額是否等於總帳控制科目。
> 
> Input :
>     --old        舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填）
>     --new        新系統未清單據表，欄位同上（必填）
>     --gl         新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Open_Items_Check.xlsx，工作表：Differences、Totals、Control Account
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_open_items.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Open Amount | 必填 | - |
| Party | 可選 | - |
| Amount | 可選 | 金額 |
| Due Date | 可選 | 到期日 |
| Currency | 可選 | 幣別、貨幣 |
| Account | 可選 | 科目、科目編號 |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Open Amount | 必填 | - |
| Party | 可選 | - |
| Amount | 可選 | 金額 |
| Due Date | 可選 | 到期日 |
| Currency | 可選 | 幣別、貨幣 |
| Account | 可選 | 科目、科目編號 |

**3. 第一張工作表（名稱任意）**（參數 `--gl`，可選）
- 新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填） |
| `--new` | `-` | 新系統未清單據表，欄位同上（必填） |
| `--gl` | `-` | 新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 185 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 191 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 207 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 212 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def sums(d, cols, amount)`（第 226 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 239 行）
- 函式 `def main()`（第 272 行）

## 執行方式
```powershell
python store/tax_finance/mig_open_items.py --old <值> --new <值>
```
