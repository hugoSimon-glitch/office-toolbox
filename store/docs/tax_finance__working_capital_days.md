# 營運資金天數 (DSO DPO DIO) 趨勢

- **檔案路徑**：`store/tax_finance/working_capital_days.py`
- **分類**：💰 稅務 / 財務
- **規模**：224 行 · 10800 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按月計算收款、付款同存貨天數，畫趨勢圖並顯示現金轉換週期。

> **程式碼內註解（Docstring）**：
> 營運資金天數 (DSO DPO DIO) 趨勢 (covers n300_py_144)
> 
> 按月計算收款、付款同存貨天數，畫趨勢圖並顯示現金轉換週期。
> 
> Input :
>     --data       月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）（必填）
>     --months     用最近幾多個月收入同成本計（可以減少季節影響）（預設 3）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Working_Capital.xlsx，工作表：Days（DSO、DPO、DIO、現金轉換週期同趨勢圖）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python working_capital_days.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Period | 必填 | - |
| Revenue | 必填 | - |
| COGS | 必填 | - |
| AR | 必填 | - |
| AP | 必填 | - |
| Inventory | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Period=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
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
| `--data` | `-` | 月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）（必填） |
| `--months` | `3` | 用最近幾多個月收入同成本計（可以減少季節影響） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 207 行）

## 執行方式
```powershell
python store/tax_finance/working_capital_days.py --data <值> --months <值>
```
