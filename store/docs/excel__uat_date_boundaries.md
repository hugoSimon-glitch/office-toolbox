# 月尾年尾日期邊界資料集

- **檔案路徑**：`store/excel/uat_date_boundaries.py`
- **分類**：📊 Excel / 對數
- **規模**：127 行 · 5711 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生閏年、月尾、財政年度交界同跨年交易日期，配合預期會計期間供測試。

> **程式碼內註解（Docstring）**：
> 月尾年尾日期邊界資料集 (covers n300_py_020)
> 
> 產生閏年、月尾、財政年度交界同跨年交易日期，配合預期會計期間供測試。
> 
> Input :
>     --from-year  開始年份（預設 2026）
>     --years      幾多年（預設 2）
>     --fy-start   財政年度開始月份（1 至 12）（預設 4）
> Output:
>     UAT_Dates.xlsx，每個日期附類型、財政年度同會計期間
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_date_boundaries.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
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
| `--from-year` | `2026` | 開始年份 |
| `--years` | `2` | 幾多年 |
| `--fy-start` | `4` | 財政年度開始月份（1 至 12） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 114 行）

## 執行方式
```powershell
python store/excel/uat_date_boundaries.py --from-year <值> --years <值>
```
