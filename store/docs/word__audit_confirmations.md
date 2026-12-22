# 審計詢證函 (Confirmation) 批量生成

- **檔案路徑**：`store/word/audit_confirmations.py`
- **分類**：📝 Word / 文件
- **規模**：175 行 · 8478 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據 AR/AP/銀行清單自動生成各對象嘅詢證函 Word 檔。

> **程式碼內註解（Docstring）**：
> Batch audit confirmation letters (AR / AP / bank) as Word files (covers py_doc_10).
> 
> Input : Excel/CSV list, one row per confirmation:
>           Type      AR | AP | Bank
>           Party     customer / supplier / bank name
>           Address   (optional, multi-line ok)
>           Attn      (optional) contact person
>           Balance   amount per our books (AR: due from party, AP: due to party)
>           Currency  (optional, default HKD)
>           Ref       (optional) our reference / account number shown on the letter
>         Plus --company, --auditor, --auditor-address and --as-at.
> Templates: built-in standard wording per type (edit TEXT below), or your own
>            .docx with {{Party}}, {{Balance}}, {{AsAt}}, {{Auditor}} ...
>            placeholders via --template (one template for all types or
>            --template-ar / --template-ap / --template-bank).
> Output: <out-dir>/<Type>_<NN>_<Party>.docx and a control list
>         Confirmation_Control.xlsx (sent date / received / agreed columns
>         left blank for you). Letters are NOT e-mailed; signatures stay
>         blank for the authorised signatory.
> 
> Example
>     python audit_confirmations.py --input confirm_list.xlsx --company "ABC Limited"         --auditor "XYZ CPA Limited" --auditor-address "Room 1, Central, Hong Kong" --as-at 2026-12-31
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Type＝AR / AP / Bank

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Type | 必填 | - |
| Party | 必填 | - |
| Balance | 必填 | - |
| Address | 可選 | - |
| Attn | 可選 | - |
| Currency | 可選 | - |
| Ref | 可選 | - |

**2. 唔係工作表**（參數 `--template`，可選）
- 自訂 Word 範本，用 {{Party}}、{{Balance}} 等變數；留空就用內置格式

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--company` | `-` | - |
| `--auditor` | `-` | - |
| `--auditor-address` | `-` | - |
| `--as-at` | `-` | yyyy-mm-dd |
| `--template` | `-` | - |
| `--template-ar` | `-` | - |
| `--template-ap` | `-` | - |
| `--template-bank` | `-` | - |
| `--out-dir` | `confirmations` | - |

## 程式結構
- 函式 `def replace_in_paragraph(p, mapping)`（第 56 行）
- 函式 `def iter_paragraphs(container)`（第 86 行）
- 函式 `def builtin_letter(v, company)`（第 95 行）
- 函式 `def main()`（第 120 行）

## 執行方式
```powershell
python store/word/audit_confirmations.py --input <值> --company <值>
```
