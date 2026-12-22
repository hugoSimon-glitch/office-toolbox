# 測試資料重設包產生器

- **檔案路徑**：`store/automation/uat_reset_pack.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：193 行 · 8430 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每輪開始前要用嘅匯入檔、列數、控制總數同檔案雜湊值打包，確保每輪用同一批資料。

> **程式碼內註解（Docstring）**：
> 測試資料重設包產生器 (covers n300_py_030)
> 
> 將每輪開始前要用嘅匯入檔、列數、控制總數同檔案雜湊值打包，確保每輪用同一批資料。
> 
> Input :
>     --folder     放晒匯入檔嘅資料夾（必填）
>     --name       今輪名稱（預設 Round1）
>     --amount-col 要計控制總數嘅欄名（預設 Amount）
>     --check      之前產生嘅 ZIP，用嚟核對資料夾有冇改過
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Reset_名稱.zip，入面有全部檔案同 manifest.json；用 --check 就只核對
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_reset_pack.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 匯入檔資料夾；冇呢個金額欄嘅檔案只計列數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Amount | 可選 | `--amount-col` |

**2. 唔係工作表**（參數 `--check`，可選）
- 之前由呢個工具產生嘅 ZIP

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `json`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 放晒匯入檔嘅資料夾（必填） |
| `--name` | `Round1` | 今輪名稱 |
| `--amount-col` | `Amount` | 要計控制總數嘅欄名 |
| `--check` | `-` | 之前產生嘅 ZIP，用嚟核對資料夾有冇改過 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def files(folder)`（第 119 行）
- 函式 `def out_path(out, src, name)`（第 130 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 142 行）
- 函式 `def main()`（第 174 行）

## 執行方式
```powershell
python store/automation/uat_reset_pack.py --folder <值> --name <值>
```
