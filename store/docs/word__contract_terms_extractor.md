# Word 合同關鍵條款/日期/金額抽取

- **檔案路徑**：`store/word/contract_terms_extractor.py`
- **分類**：📝 Word / 文件
- **規模**：108 行 · 5668 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用正則表達式抽取合約金額、續約日、雙方名稱匯總 Excel。

> **程式碼內註解（Docstring）**：
> Pull key terms out of Word contracts into one Excel register (covers py_doc_06).
> 
> For each .docx in a folder the script looks for (regular expressions - a
> starting point, always review the "Context" column):
>   * Parties          "between X ... and Y", "This Agreement is made ... by X"
>                      and Chinese "甲方：X", "乙方：Y"
>   * Contract date    "dated 1 January 2026", "made on ..."
>   * Start / end      "commencing on / from ...", "expire(s) on ...",
>                      "until ...", "for a term of N years/months"
>   * Renewal          sentences with renew / renewal / auto-renew / extension
>                      and notice periods ("N days' notice")
>   * Amounts          HK$ / HKD / US$ / USD / RMB / $ amounts (largest listed first)
>   * Governing law    "governed by the laws of ..."
> Dates are read in day-first order (HK style): 01/02/2026 = 1 Feb 2026.
> Output: Contract_Register.xlsx: one row per file (summary) + "Details"
>         sheet with every hit and the sentence it came from.
> 
> Example
>     python contract_terms_extractor.py --folder contracts
> 
> Dependencies: python-docx, re, pandas

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 合約資料夾 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--out` | `Contract_Register.xlsx` | - |

## 程式結構
- 函式 `def doc_text(path)`（第 48 行）
- 函式 `def amount_value(s)`（第 57 行）
- 函式 `def context(text, start, end, width)`（第 66 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/word/contract_terms_extractor.py --folder <值> --out <值>
```
