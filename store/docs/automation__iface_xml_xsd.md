# XML 介面檔 XSD 驗證與摘要

- **檔案路徑**：`store/automation/iface_xml_xsd.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：160 行 · 6879 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 XSD 規格批量驗證 XML 檔，列出錯誤行號同重要交易欄位摘要。

> **程式碼內註解（Docstring）**：
> XML 介面檔 XSD 驗證與摘要 (covers n300_py_081)
> 
> 用 XSD 規格批量驗證 XML 檔，列出錯誤行號同重要交易欄位摘要。
> 
> Input :
>     --folder     XML 檔案資料夾（必填）
>     --xsd        XSD 規格檔（必填）
>     --fields     要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount
> Output:
>     XML_Check.xlsx，工作表：Files、Errors、Fields
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_xml_xsd.py --folder folder --xsd xsd.xlsx
> 
> Dependencies: pandas, openpyxl, lxml

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- XML 檔資料夾

**2. 唔係工作表**（參數 `--xsd`，必須）
- XSD 規格檔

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | XML 檔案資料夾（必填） |
| `--xsd` | `-` | XSD 規格檔（必填） |
| `--fields` | `-` | 要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 42 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 47 行）
- 函式 `def out_path(out, src, name)`（第 58 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 70 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 110 行）
- 函式 `def main()`（第 144 行）

## 執行方式
```powershell
python store/automation/iface_xml_xsd.py --folder <值> --xsd <值>
```
