# 電郵 EML 檔批量整理成清單

- **檔案路徑**：`store/automation/eml_index.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：163 行 · 7151 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取另存嘅 EML 檔，抽取日期、寄件人、主旨同附件名，方便整理審計證據。

> **程式碼內註解（Docstring）**：
> 電郵 EML 檔批量整理成清單 (covers n300_py_125)
> 
> 讀取另存嘅 EML 檔，抽取日期、寄件人、主旨同附件名，方便整理審計證據。
> 
> Input :
>     --folder     EML 檔資料夾（必填）
>     --word       主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵）
> Output:
>     Email_Index.xlsx，有日期、寄件人、收件人、主旨、附件名同內文開頭
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python eml_index.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- EML 電郵檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `email`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | EML 檔資料夾（必填） |
| `--word` | `-` | 主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 26 行）
- 函式 `def txt(v)`（第 31 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 40 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 45 行）
- 函式 `def out_path(out, src, name)`（第 56 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 68 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 108 行）
- 函式 `def main()`（第 148 行）

## 執行方式
```powershell
python store/automation/eml_index.py --folder <值> --word <值>
```
