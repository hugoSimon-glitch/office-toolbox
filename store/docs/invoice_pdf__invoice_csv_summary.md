# 發票 / 開支明細彙總報表

- **檔案路徑**：`store/invoice_pdf/invoice_csv_summary.py`
- **分類**：🧾 發票 / PDF
- **規模**：74 行 · 2624 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取發票或開支清單（CSV / Excel），按供應商 / 類別自動計出總額、筆數與佔比，輸出多工作表 Excel 摘要（含類別匯總與供應商匯總）。

> **程式碼內註解（Docstring）**：
> 發票 / 開支明細彙總報表
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | `--vendor` |
| Category | 必填 | `--cat` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `by_cat.to_excel()` 輸出報表或檔案
- `by_vendor.to_excel()` 輸出報表或檔案
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--vendor` | `Vendor` | - |
| `--cat` | `Category` | - |
| `--amount` | `Amount` | - |

## 程式結構
- 函式 `def main()`（第 16 行）

## 執行方式
```powershell
python store/invoice_pdf/invoice_csv_summary.py --file <值> --vendor <值>
```
