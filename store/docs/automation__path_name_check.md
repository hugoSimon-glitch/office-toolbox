# 長路徑與非法檔名檢查

- **檔案路徑**：`store/automation/path_name_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：128 行 · 6677 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料夾，列出路徑過長、保留字、尾端空格同搬去 SharePoint 可能失敗嘅檔名。

> **程式碼內註解（Docstring）**：
> 長路徑與非法檔名檢查 (covers n300_py_122)
> 
> 掃描資料夾，列出路徑過長、保留字、尾端空格同搬去 SharePoint 可能失敗嘅檔名。
> 
> Input :
>     --folder     要檢查嘅資料夾（必填）
>     --target     將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度）
>     --max        SharePoint 路徑長度上限（預設 400）
> Output:
>     Path_Check.xlsx，列出過長、保留字、特殊字元、尾端空格同大小寫重複；唔會改名
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python path_name_check.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何檔案資料夾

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
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要檢查嘅資料夾（必填） |
| `--target` | `-` | 將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度） |
| `--max` | `400` | SharePoint 路徑長度上限 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 112 行）

## 執行方式
```powershell
python store/automation/path_name_check.py --folder <值> --target <值>
```
