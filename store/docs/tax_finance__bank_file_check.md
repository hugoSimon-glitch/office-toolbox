# 銀行付款檔測試驗證器

- **檔案路徑**：`store/tax_finance/bank_file_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：291 行 · 14083 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按銀行提供欄位規格核對測試付款檔嘅總數、總額、日期同戶口格式，結果只作 UAT 檢查。

> **程式碼內註解（Docstring）**：
> 銀行付款檔測試驗證器 (covers n300_py_086)
> 
> 按銀行提供欄位規格核對測試付款檔嘅總數、總額、日期同戶口格式，結果只作 UAT 檢查。
> 
> Input :
>     --file       測試付款檔（CSV 或 Excel，有標題列）（必填）
>     --spec       銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填）
>     --count      預期付款筆數
>     --total      預期付款總額
>     --pay-date   預期付款日
>     --amount-col 金額欄名（預設 Amount）
>     --date-col   付款日欄名（預設 Date）
>     --account-col 收款戶口欄名（預設 Account）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Bank_File_Check.xlsx，只作 UAT 檢查，唔會連去銀行或者付款；戶口號碼會遮蓋
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python bank_file_check.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 其他欄名要同規格表嘅 Field 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Amount | 必填 | `--amount-col` |
| Date | 可選 | `--date-col` |
| Account | 可選 | `--account-col` |

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| MaxLen | 可選 | - |
| Pattern | 可選 | - |
| Format | 可選 | - |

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 測試付款檔（CSV 或 Excel，有標題列）（必填） |
| `--spec` | `-` | 銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填） |
| `--count` | `-` | 預期付款筆數 |
| `--total` | `-` | 預期付款總額 |
| `--pay-date` | `-` | 預期付款日 |
| `--amount-col` | `Amount` | 金額欄名 |
| `--date-col` | `Date` | 付款日欄名 |
| `--account-col` | `Account` | 收款戶口欄名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 48 行）
- 函式 `def txt(v)`（第 53 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 62 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 105 行）
- 函式 `def num(series)`（第 109 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 124 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 137 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 149 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 189 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 195 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 200 行）
- 函式 `def main()`（第 268 行）

## 執行方式
```powershell
python store/tax_finance/bank_file_check.py --file <值> --spec <值>
```
