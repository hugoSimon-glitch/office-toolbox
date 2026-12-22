# 測試資料完整性預檢

- **檔案路徑**：`store/excel/uat_data_precheck.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 10106 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
開始 UAT 前檢查每個個案引用嘅客戶、產品同訂單喺主檔入面係咪存在同有效。

> **程式碼內註解（Docstring）**：
> 測試資料完整性預檢 (covers n300_py_025)
> 
> 開始 UAT 前檢查每個個案引用嘅客戶、產品同訂單喺主檔入面係咪存在同有效。
> 
> Input :
>     --cases      個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填）
>     --master     主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填）
>     --id-col     主檔編號欄名（預設 ID）
>     --status-col 主檔狀態欄名（預設 Status）
>     --active     視為有效嘅狀態（預設 Active;啟用;有效;Open）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Data_Precheck.xlsx，工作表：Issues、Cases（可以開始或要處理）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_data_precheck.py --cases cases.xlsx --master master.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Data Type | 必填 | - |
| Data ID | 必填 | - |

**2. （同 Data Type 一樣嘅工作表名）**（參數 `--master`，必須）
- 每種資料一張工作表，例如 Customer、Vendor

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id-col` |
| Status | 可選 | `--status-col` |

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填） |
| `--master` | `-` | 主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填） |
| `--id-col` | `ID` | 主檔編號欄名 |
| `--status-col` | `Status` | 主檔狀態欄名 |
| `--active` | `Active;啟用;有效;Open` | 視為有效嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def many(v)`（第 105 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 110 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 122 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 162 行）
- 函式 `def main()`（第 189 行）

## 執行方式
```powershell
python store/excel/uat_data_precheck.py --cases <值> --master <值>
```
