# Excel 檔案密碼保護與巨集清單

- **檔案路徑**：`store/excel/excel_security_list.py`
- **分類**：📊 Excel / 對數
- **規模**：149 行 · 7508 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料夾，列出每個 Excel 是否加密、含巨集、外部連結或者隱藏工作表。

> **程式碼內註解（Docstring）**：
> Excel 檔案密碼保護與巨集清單 (covers n300_py_127)
> 
> 掃描資料夾，列出每個 Excel 是否加密、含巨集、外部連結或者隱藏工作表。
> 
> Input :
>     --folder     Excel 檔資料夾（必填）
> Output:
>     Excel_Security.xlsx，列出開檔密碼、工作簿保護、巨集、外部連結、隱藏工作表同資料連線；唔會嘗試解除密碼
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_security_list.py --folder folder
> 
> Dependencies: pandas, openpyxl, lxml

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何 Excel 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | Excel 檔資料夾（必填） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def files(folder)`（第 32 行）
- 函式 `def out_path(out, src, name)`（第 43 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 55 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 95 行）
- 函式 `def main()`（第 135 行）

## 執行方式
```powershell
python store/excel/excel_security_list.py --folder <值> --out <值>
```
