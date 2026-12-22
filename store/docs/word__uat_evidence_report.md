# 截圖證據自動編成 Word 報告

- **檔案路徑**：`store/word/uat_evidence_report.py`
- **分類**：📝 Word / 文件
- **規模**：191 行 · 8758 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每個個案資料夾嘅截圖按步驟排入 Word，加個案編號、測試員、結果同圖片標題。

> **程式碼內註解（Docstring）**：
> 截圖證據自動編成 Word 報告 (covers n300_py_033)
> 
> 將每個個案資料夾嘅截圖按步驟排入 Word，加個案編號、測試員、結果同圖片標題。
> 
> Input :
>     --folder     證據資料夾，每個個案一個子資料夾（必填）
>     --cases      個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected
>     --title      報告標題（預設 UAT-測試證據報告）
>     --width      圖片闊度（厘米）（預設 15）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence.docx，每個個案一節，圖片按檔名次序
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_report.py --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx, Pillow

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾，每個個案一個子資料夾，名稱＝Case ID

**2. 第一張工作表（名稱任意）**（參數 `--cases`，可選）
- 個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Title | 可選 | 標題、名稱、Summary |
| Tester | 可選 | 測試員、Tested By |
| Result | 可選 | 結果、測試結果 |
| Actual | 可選 | 實際結果、Actual Result |
| Expected | 可選 | 預期結果、Expected Result |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾，每個個案一個子資料夾（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected |
| `--title` | `UAT-測試證據報告` | 報告標題 |
| `--width` | `15` | 圖片闊度（厘米） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 104 行）
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 127 行）
- 函式 `def main()`（第 172 行）

## 執行方式
```powershell
python store/word/uat_evidence_report.py --folder <值> --cases <值>
```
