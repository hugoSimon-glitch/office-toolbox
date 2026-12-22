# 測試資料敏感內容掃描

- **檔案路徑**：`store/automation/sensitive_scan.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：181 行 · 8871 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描測試檔入面似電話、電郵、身份證或者戶口號碼嘅內容，只輸出位置同遮蓋值。

> **程式碼內註解（Docstring）**：
> 測試資料敏感內容掃描 (covers n300_py_101)
> 
> 掃描測試檔入面似電話、電郵、身份證或者戶口號碼嘅內容，只輸出位置同遮蓋值。
> 
> Input :
>     --folder     要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填）
>     --allow      視為測試用嘅電郵網域（預設 example.com;example.org;test.com）
> Output:
>     Sensitive_Scan.xlsx，只列位置同遮蓋後嘅值，唔會寫出原文
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python sensitive_scan.py --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何資料夾；Excel 會掃描全部工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填） |
| `--allow` | `example.com;example.org;test.com` | 視為測試用嘅電郵網域 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def txt(v)`（第 35 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 44 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 49 行）
- 函式 `def out_path(out, src, name)`（第 60 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 72 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 112 行）
- 函式 `def main()`（第 166 行）

## 執行方式
```powershell
python store/automation/sensitive_scan.py --folder <值> --allow <值>
```
