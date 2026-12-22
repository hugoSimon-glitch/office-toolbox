# 智能模糊比對 (Fuzzy Match 供應商名)

- **檔案路徑**：`store/excel/fuzzy_match_names.py`
- **分類**：📊 Excel / 對數
- **規模**：103 行 · 4405 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
配對拼法略有不同嘅公司名稱（如 Ltd vs Limited）。

> **程式碼內註解（Docstring）**：
> Fuzzy-match company / vendor names between two lists (covers py_xl_06).
> 
> Typical use: match bank-statement payer names, or an old vendor list, to
> the vendor master when spelling differs ("ABC Co., Ltd" vs "A.B.C. Company
> Limited").
> Steps
>   1. names are normalised: upper case, punctuation removed, common legal
>      words removed (LIMITED/LTD/CO/COMPANY/HK/HONG KONG/INC/CORP/PLC/LLC),
>      "&" -> AND, full-width -> normal
>   2. exact match on the normalised name first
>   3. otherwise difflib similarity (0-100) against every master name; the
>      best match is taken if score >= --min-score (default 85), and listed
>      as "REVIEW" if between --review-score (default 70) and min-score
> Input : --left file/column (names to match) and --right file/column (master)
> Output: Excel with left name, best master name, score, status
>         (EXACT (normalised) / FUZZY / REVIEW / NO MATCH) and the 2nd best candidate.
> 
> Example
>     python fuzzy_match_names.py --left bank_payers.xlsx --left-col Payer --right vendor_master.xlsx --right-col "Vendor Name"
> 
> Dependencies: pandas, difflib (standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--left`，必須）
- 要配對嘅名單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --left-col 填嘅欄名） | 必填 | `--left-col` |

**2. 第一張工作表（名稱任意）**（參數 `--right`，必須）
- 主檔名單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --right-col 填嘅欄名） | 必填 | `--right-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `out.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `pathlib`, `re`, `unicodedata`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--left` | `-` | - |
| `--left-col` | `-` | - |
| `--right` | `-` | - |
| `--right-col` | `-` | - |
| `--min-score` | `85` | - |
| `--review-score` | `70` | - |
| `--keep-legal-words` | `-` | do not drop LTD, LIMITED, CO ... |
| `--out` | `Fuzzy_Match.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def norm(name, drop_words)`（第 45 行）
- 函式 `def score(a, b)`（第 59 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/excel/fuzzy_match_names.py --left <值> --left-col <值>
```
