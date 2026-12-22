# 報表總數回溯交易明細核對

- **檔案路徑**：`store/excel/report_total_trace.py`
- **分類**：📊 Excel / 對數
- **規模**：243 行 · 11715 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由明細重新計算小計同總計，對返系統報表，指出邊個分組對唔上。

> **程式碼內註解（Docstring）**：
> 報表總數回溯交易明細核對 (covers n300_py_077)
> 
> 由明細重新計算小計同總計，對返系統報表，指出邊個分組對唔上。
> 
> Input :
>     --report     系統報表，有分組欄同金額欄（必填）
>     --detail     交易明細，有相同分組欄同金額欄（必填）
>     --group      分組欄，用 ; 分隔，例如 Company;Account（必填）
>     --amount-col 金額欄名（兩份表相同）（預設 Amount）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Report_Total_Trace.xlsx，工作表：Groups、Totals；報表入面寫住 Total 或合計嘅列會當總計
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_total_trace.py --report report.xlsx --detail detail --group group
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--report`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --group 填嘅欄名） | 必填 | `--group` |
| Amount | 必填 | `--amount-col` |

**2. 第一張工作表（名稱任意）**（參數 `--detail`，必須）
- 分組欄名要同報表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --group 填嘅欄名） | 必填 | `--group` |
| Amount | 必填 | `--amount-col` |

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
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--report` | `-` | 系統報表，有分組欄同金額欄（必填） |
| `--detail` | `-` | 交易明細，有相同分組欄同金額欄（必填） |
| `--group` | `-` | 分組欄，用 ; 分隔，例如 Company;Account（必填） |
| `--amount-col` | `Amount` | 金額欄名（兩份表相同） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 178 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def sums(d, cols, amount)`（第 184 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 223 行）

## 執行方式
```powershell
python store/excel/report_total_trace.py --report <值> --detail <值>
```
