# 證據檔案雜湊值清單（防改動）

- **檔案路徑**：`store/automation/uat_evidence_hash.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：208 行 · 9719 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
為所有證據檔計算 SHA-256、大小同時間，下次執行可列出被改、被刪同新增檔案。

> **程式碼內註解（Docstring）**：
> 證據檔案雜湊值清單（防改動） (covers n300_py_035)
> 
> 為所有證據檔計算 SHA-256、大小同時間，下次執行可列出被改、被刪同新增檔案。
> 
> Input :
>     --folder     證據資料夾（必填）
>     --old        上次產生嘅清單檔，用嚟比較
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence_Hash.xlsx，工作表：Files、Changes（有 --old 先會比較）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_hash.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾

**2. Files**（參數 `--old`，可選）
- 上次由呢個工具產生嘅清單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 檔案 | 必填 | - |
| SHA-256 | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 檔案=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾（必填） |
| `--old` | `-` | 上次產生嘅清單檔，用嚟比較 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def files(folder)`（第 104 行）
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/automation/uat_evidence_hash.py --folder <值> --old <值>
```
