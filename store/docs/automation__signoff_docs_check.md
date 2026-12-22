# 簽收文件齊備檢查

- **檔案路徑**：`store/automation/signoff_docs_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：235 行 · 11646 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按模組檢查簽收檔、版本、日期同簽署人欄位，列出仍欠文件嘅部門。

> **程式碼內註解（Docstring）**：
> 簽收文件齊備檢查 (covers n300_py_111)
> 
> 按模組檢查簽收檔、版本、日期同簽署人欄位，列出仍欠文件嘅部門。
> 
> Input :
>     --modules    模組表，欄位：Module，可加 Department、Version（預期版本）（必填）
>     --folder     簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填）
>     --signer     簽署人欄位名稱（預設 簽署人;簽名;Signed-by;Signature）
>     --date       日期欄位名稱（預設 日期;Date）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Signoff_Check.xlsx，列出欠文件、版本唔啱同未簽部分；掃描 PDF 只能檢查檔名
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python signoff_docs_check.py --modules modules.xlsx --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx, pypdf

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--modules`，必須）
- 模組表，欄位：Module，可加 Department、Version（預期版本）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Department | 可選 | 部門 |
| Version | 可選 | 版本 |

**2. 唔係工作表**（參數 `--folder`，必須）
- 簽收文件資料夾（docx / pdf），檔名要包括模組名稱

**唔同名點算**：欄名唔同：填 --map，例如 Module=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--modules` | `-` | 模組表，欄位：Module，可加 Department、Version（預期版本）（必填） |
| `--folder` | `-` | 簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填） |
| `--signer` | `簽署人;簽名;Signed-by;Signature` | 簽署人欄位名稱 |
| `--date` | `日期;Date` | 日期欄位名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 107 行）
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 216 行）

## 執行方式
```powershell
python store/automation/signoff_docs_check.py --modules <值> --folder <值>
```
