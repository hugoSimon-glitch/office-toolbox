# 缺陷預計關閉日期推算

- **檔案路徑**：`store/excel/defect_close_forecast.py`
- **分類**：📊 Excel / 對數
- **規模**：210 行 · 10222 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按近幾日平均關閉速度推算餘下缺陷完成日期，並列出樂觀、正常同保守三個情況。

> **程式碼內註解（Docstring）**：
> 缺陷預計關閉日期推算 (covers n300_py_058)
> 
> 按近幾日平均關閉速度推算餘下缺陷完成日期，並列出樂觀、正常同保守三個情況。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Created、Closed（必填）
>     --days       用最近幾多個工作日計速度（預設 10）
>     --asof       計至邊日（留空就係今日）
>     --target     目標完成日，會計出每日要關幾多張
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Forecast.xlsx，有樂觀、正常、保守三個情況
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_close_forecast.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Created、Closed

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Created | 必填 | 開單日期、Created Date |
| Closed | 必填 | 關閉日期、Closed Date |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Created、Closed（必填） |
| `--days` | `10` | 用最近幾多個工作日計速度 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--target` | `-` | 目標完成日，會計出每日要關幾多張 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 102 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/defect_close_forecast.py --defects <值> --days <值>
```
