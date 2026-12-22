# 遷移前後控制總數核對

- **檔案路徑**：`store/database/mig_control_totals.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：183 行 · 7894 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較舊系統同新系統各表列數、金額總和、最早及最遲日期，輸出通過或失敗結果。

> **程式碼內註解（Docstring）**：
> 遷移前後控制總數核對 (covers n300_py_061)
> 
> 比較舊系統同新系統各表列數、金額總和、最早及最遲日期，輸出通過或失敗結果。
> 
> Input :
>     --old        舊系統 Excel，每張工作表一個資料表（必填）
>     --new        新系統 Excel，工作表名同舊系統一樣（必填）
>     --tol        金額容忍差額（預設 0.01）
> Output:
>     Migration_Control.xlsx，每個表比較列數、數字欄總和、最早同最遲日期
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_control_totals.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--old`，必須）
- 每張工作表＝一個資料表；工作表名自由，但新舊要一樣；數字欄會自動計總數

**2. 全部工作表（名稱任意）**（參數 `--new`，必須）
- 工作表名同欄名要同舊系統檔一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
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
| `--old` | `-` | 舊系統 Excel，每張工作表一個資料表（必填） |
| `--new` | `-` | 新系統 Excel，工作表名同舊系統一樣（必填） |
| `--tol` | `0.01` | 金額容忍差額 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def key(series)`（第 42 行）
- 函式 `def num(series)`（第 46 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 61 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 74 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 86 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 126 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 131 行）
- 函式 `def main()`（第 167 行）

## 執行方式
```powershell
python store/database/mig_control_totals.py --old <值> --new <值>
```
