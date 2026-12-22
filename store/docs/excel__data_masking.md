# 敏感資料匿名化工具 (Data Masking)

- **檔案路徑**：`store/excel/data_masking.py`
- **分類**：📊 Excel / 對數
- **規模**：172 行 · 8156 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動將真實公司名、電話、戶口轉成代號，方便安全交俾 AI 分析。

> **程式碼內註解（Docstring）**：
> 敏感資料匿名化工具 Data Masking (covers py2_xl_03)
> 
> Replaces real names, phone numbers, account numbers and e-mails with codes,
> so a file can be shared or given to an AI tool. The same real value always
> gets the same code, across every sheet and every run that uses the same key file.
> 
> Input : --input Excel/CSV and one or more rules  --mask "Column=type"
>           name     -> Client_001, Client_002 ... (prefix with --prefix "Column=Vendor")
>           company  -> same as name, prefix "Company"
>           phone    -> 9XXX-XX12 style: only the last 2 digits kept
>           account  -> ****-***-123: only the last 3 digits kept
>           email    -> user_001@example.com
>           id       -> ID_001 (HKID, staff ID ...)
>           drop     -> column emptied
>         --text-cols "Description,Remarks": real values found inside these
>         free-text columns (from the masked name/company columns) are replaced too.
>         --key masking_key.xlsx: mapping file to reuse (and update) between runs.
> Output: <name>_masked.xlsx (all sheets for Excel input) and the key file.
>         KEEP THE KEY FILE PRIVATE: it turns the codes back into real values.
>         Do not send it together with the masked file.
> 
> Example
>     python data_masking.py --input ar_ledger.xlsx --mask "Customer=name" --mask "Phone=phone" --mask "Bank A/C=account"
>     python data_masking.py --input ap.xlsx --mask "Vendor=company" --prefix "Vendor=Vendor" --text-cols Description --key ap_key.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 要遮蓋嘅欄用 --mask 指定，例如 Customer=name;Phone=phone

**2. 唔係工作表**（參數 `--key`，可選）
- 對照表檔案，第一次執行會自動建立

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--mask` | `-` | "Column=name|company|phone|account|email|id|drop" |
| `--prefix` | `-` | "Column=Prefix" |
| `--text-cols` | `-` | - |
| `--key` | `masking_key.xlsx` | - |
| `--out` | `-` | - |

## 程式結構
- 類別 `class Masker`（第 89 行）— 方法：`__init__()`, `code()`, `apply()`
- 函式 `def default_out(src, name)`（第 36 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 41 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 69 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 80 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 126 行）

## 執行方式
```powershell
python store/excel/data_masking.py --input <值> --mask <值>
```
