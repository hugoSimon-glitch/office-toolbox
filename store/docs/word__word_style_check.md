# Word 文件樣式一致性檢查

- **檔案路徑**：`store/word/word_style_check.py`
- **分類**：📝 Word / 文件
- **規模**：171 行 · 7565 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出文件字型、字號、標題層級同段落樣式偏離範本嘅位置。

> **程式碼內註解（Docstring）**：
> Word 文件樣式一致性檢查 (covers n300_py_135)
> 
> 列出文件字型、字號、標題層級同段落樣式偏離範本嘅位置。
> 
> Input :
>     --file       要檢查嘅 Word 檔 (.docx)（必填）
>     --template   標準範本檔（留空就同文件本身最常用格式比較）
> Output:
>     Style_Check.xlsx，列出字型、字號、標題層級同手動格式偏離嘅位置；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_style_check.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--template`，可選）
- 標準 Word 範本

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Word 檔 (.docx)（必填） |
| `--template` | `-` | 標準範本檔（留空就同文件本身最常用格式比較） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 156 行）

## 執行方式
```powershell
python store/word/word_style_check.py --file <值> --template <值>
```
