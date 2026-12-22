# 付款分拆避開審批上限偵測

- **檔案路徑**：`store/tax_finance/payment_split_detect.py`
- **分類**：💰 稅務 / 財務
- **規模**：235 行 · 11582 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出同一供應商短時間內多筆貼近審批上限嘅付款，合計後列作覆核清單。

> **程式碼內註解（Docstring）**：
> 付款分拆避開審批上限偵測 (covers n300_py_141)
> 
> 搵出同一供應商短時間內多筆貼近審批上限嘅付款，合計後列作覆核清單。
> 
> Input :
>     --payments   付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填）
>     --limit      審批上限金額（必填）
>     --near       達到上限幾多百分比就當貼近（預設 80）
>     --days       幾多日內當作短時間（預設 7）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Split_Payments.xlsx，工作表：Groups、Details、Just Below；只作覆核，唔代表違規
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python payment_split_detect.py --payments payments.xlsx --limit limit
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payments`，必須）
- 付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | 供應商 |
| Date | 必填 | 日期 |
| Amount | 必填 | 金額 |
| Document | 可選 | - |
| Approver | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**唔同名點算**：欄名唔同：填 --map，例如 Vendor=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--payments` | `-` | 付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填） |
| `--limit` | `-` | 審批上限金額（必填） |
| `--near` | `80` | 達到上限幾多百分比就當貼近 |
| `--days` | `7` | 幾多日內當作短時間 |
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
- 函式 `def run(a)`（第 185 行）
- 函式 `def main()`（第 216 行）

## 執行方式
```powershell
python store/tax_finance/payment_split_detect.py --payments <值> --limit <值>
```
