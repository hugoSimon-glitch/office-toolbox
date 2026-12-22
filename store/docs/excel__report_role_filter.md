# 報表權限過濾結果核對

- **檔案路徑**：`store/excel/report_role_filter.py`
- **分類**：📊 Excel / 對數
- **規模**：227 行 · 11422 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較不同角色匯出同一報表嘅公司、部門同列數，確認只見到獲授權資料。

> **程式碼內註解（Docstring）**：
> 報表權限過濾結果核對 (covers n300_py_088)
> 
> 比較不同角色匯出同一報表嘅公司、部門同列數，確認只見到獲授權資料。
> 
> Input :
>     --folder     各角色匯出檔資料夾，檔名就係角色名稱（必填）
>     --matrix     授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填）
>     --full       完整報表（用嚟核對應該見到幾多列）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Role_Filter_Check.xlsx，工作表：Summary、Unauthorised Rows、Missing Rows
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_role_filter.py --folder folder --matrix matrix.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 各角色匯出檔資料夾，檔名＝角色名稱

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**2. 第一張工作表（名稱任意）**（參數 `--matrix`，必須）
- 授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**3. 第一張工作表（名稱任意）**（參數 `--full`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Company=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--folder` | `-` | 各角色匯出檔資料夾，檔名就係角色名稱（必填） |
| `--matrix` | `-` | 授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填） |
| `--full` | `-` | 完整報表（用嚟核對應該見到幾多列） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 106 行）
- 函式 `def out_path(out, src, name)`（第 117 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 129 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 169 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 209 行）

## 執行方式
```powershell
python store/excel/report_role_filter.py --folder <值> --matrix <值>
```
