# 已離職與停用用戶權限覆核

- **檔案路徑**：`store/excel/leaver_access_review.py`
- **分類**：📊 Excel / 對數
- **規模**：250 行 · 12162 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較員工狀態檔同系統帳戶，列出離職仍啟用、冇對應員工同重複帳戶。

> **程式碼內註解（Docstring）**：
> 已離職與停用用戶權限覆核 (covers n300_py_097)
> 
> 比較員工狀態檔同系統帳戶，列出離職仍啟用、冇對應員工同重複帳戶。
> 
> Input :
>     --staff      員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填）
>     --accounts   系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填）
>     --left       視為離職嘅狀態（預設 Left;Terminated;Resigned;Inactive;離職）
>     --active     視為帳戶仍然有效（預設 Active;Enabled;啟用）
>     --idle       幾多日冇登入就提示（預設 90）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Leaver_Access.xlsx，工作表：Issues、Summary；只作覆核，唔會停用帳戶
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python leaver_access_review.py --staff staff.xlsx --accounts accounts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--staff`，必須）
- 員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Staff ID | 必填 | - |
| Status | 必填 | 狀態 |
| Name | 可選 | 姓名、名稱 |
| Last Day | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--accounts`，必須）
- 系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Staff ID | 必填 | - |
| Status | 必填 | 狀態 |
| Last Login | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Staff ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--staff` | `-` | 員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填） |
| `--accounts` | `-` | 系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填） |
| `--left` | `Left;Terminated;Resigned;Inactive;離職` | 視為離職嘅狀態 |
| `--active` | `Active;Enabled;啟用` | 視為帳戶仍然有效 |
| `--idle` | `90` | 幾多日冇登入就提示 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 104 行）
- 函式 `def day(series)`（第 108 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 178 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 183 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 229 行）

## 執行方式
```powershell
python store/excel/leaver_access_review.py --staff <值> --accounts <值>
```
