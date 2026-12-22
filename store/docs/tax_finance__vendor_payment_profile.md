# 供應商付款習慣與集中度分析

- **檔案路徑**：`store/tax_finance/vendor_payment_profile.py`
- **分類**：💰 稅務 / 財務
- **規模**：224 行 · 11374 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按供應商計算付款總額、佔比、平均付款日同提早或延遲付款情況。

> **程式碼內註解（Docstring）**：
> 供應商付款習慣與集中度分析 (covers n300_py_142)
> 
> 按供應商計算付款總額、佔比、平均付款日同提早或延遲付款情況。
> 
> Input :
>     --payments   付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填）
>     --top        列出佔總額頭幾多百分比嘅供應商做重點（預設 80）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Vendor_Profile.xlsx，工作表：Vendors、Concentration、By Month
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python vendor_payment_profile.py --payments payments.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payments`，必須）
- 付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | 供應商 |
| Amount | 必填 | 金額 |
| Payment Date | 必填 | - |
| Due Date | 可選 | 到期日 |
| Invoice Date | 可選 | - |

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
| `--payments` | `-` | 付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填） |
| `--top` | `80` | 列出佔總額頭幾多百分比嘅供應商做重點 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 131 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 143 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 183 行）
- 函式 `def main()`（第 207 行）

## 執行方式
```powershell
python store/tax_finance/vendor_payment_profile.py --payments <值> --top <值>
```
