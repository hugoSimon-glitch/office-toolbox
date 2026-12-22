# 設定值環境比較 (UAT 對 PROD)

- **檔案路徑**：`store/automation/config_env_compare.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：215 行 · 10744 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較兩個環境匯出設定，分開預期不同同未批准差異，並遮住含密碼字眼嘅值。

> **程式碼內註解（Docstring）**：
> 設定值環境比較 (UAT 對 PROD) (covers n300_py_102)
> 
> 比較兩個環境匯出設定，分開預期不同同未批准差異，並遮住含密碼字眼嘅值。
> 
> Input :
>     --uat        UAT 設定匯出表，欄位：Key、Value（必填）
>     --prod       PROD 設定匯出表，欄位：Key、Value（必填）
>     --approved   已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Config_Compare.xlsx，工作表：Differences、Summary；含密碼字眼嘅值會遮住
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python config_env_compare.py --uat uat.xlsx --prod prod.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--uat`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Value | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--prod`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Value | 必填 | - |

**3. 第一張工作表（名稱任意）**（參數 `--approved`，可選）
- 已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Reason | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Key=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `fnmatch`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--uat` | `-` | UAT 設定匯出表，欄位：Key、Value（必填） |
| `--prod` | `-` | PROD 設定匯出表，欄位：Key、Value（必填） |
| `--approved` | `-` | 已批准差異表，欄位：Key，可加 Reason（Key 可以用 *） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 101 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 113 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 153 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 158 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 172 行）
- 函式 `def main()`（第 197 行）

## 執行方式
```powershell
python store/automation/config_env_compare.py --uat <值> --prod <值>
```
