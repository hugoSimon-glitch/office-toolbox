# 應收帳齡分析（AR 簡易版，自動讀 data_in）

- **檔案路徑**：`store/tax_finance/ar_aging_report.py`
- **分類**：💰 稅務 / 財務
- **規模**：105 行 · 4213 bytes · 更新時間 `2026-12-20 03:19`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取未收發票 Excel/CSV，按截止日期自動分組到 Current / 1-30 / 31-60 / 61-90 / 90+ 日區間，並按客戶匯總輸出雙工作表 Excel。

> **程式碼內註解（Docstring）**：
> 應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+)。
> 
> 讀取 PYSTORE_DATA_IN 內嘅未收發票 Excel/CSV，按截止日期自動分組到
> Current / 0-30 / 31-60 / 61-90 / 90+ 日區間，並輸出客戶匯總同明細至
> PYSTORE_DATA_OUT/ar_aging_report.xlsx。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 留空就用 data_in 第一個檔案

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Customer | 必填 | `--customer` |
| DueDate | 必填 | `--date` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `pivot.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 未收發票檔名（放於 data_in） |
| `--customer` | `Customer` | 客戶名稱欄位 |
| `--date` | `DueDate` | 到期日 / 發票日期欄位 |
| `--amount` | `Amount` | 未收金額欄位 |
| `--cutoff` | `-` | 截止日期 YYYY-MM-DD |
| `--output` | `ar_aging_report.xlsx` | 輸出檔名 |

## 程式結構
- 函式 `def classify_bucket(days_overdue)`（第 17 行）
- 函式 `def main()`（第 29 行）

## 執行方式
```powershell
python store/tax_finance/ar_aging_report.py --file <值> --customer <值>
```
