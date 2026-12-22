# 單據 / 發票檔案批量改名 (YYYYMMDD_供應商_金額)

- **檔案路徑**：`store/invoice_pdf/rename_receipts.py`
- **分類**：🧾 發票 / PDF
- **規模**：147 行 · 5544 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取檔案列表或對照 Excel，自動將掃描單據如 IMG_001.pdf 批量改名為標準格式，方便審計查數。

> **程式碼內註解（Docstring）**：
> Batch-rename scanned receipts / invoices to YYYYMMDD_Vendor_Amount.ext (covers idea_invoice_rename).
> 
> Step 1 - make a mapping sheet listing every file in the folder:
>     python rename_receipts.py --folder scans --make-template
>     -> scans/rename_map.xlsx with columns File | Date | Vendor | Amount
>        (fill in Date, Vendor, Amount; leave a row blank to skip that file)
> Step 2 - preview (nothing is renamed):
>     python rename_receipts.py --folder scans --map scans/rename_map.xlsx
> Step 3 - rename for real:
>     python rename_receipts.py --folder scans --map scans/rename_map.xlsx --apply
> 
> New name: 20261205_ABC_Trading_Ltd_1234.50.pdf
>     * date accepts Excel dates, 2026-12-05, 05/12/2026 (day first)
>     * vendor: characters not allowed in file names removed, spaces -> "_"
>     * amount: 2 decimals, no thousands separator
>     * if the name is taken, _2, _3 ... is added
>     * every rename is written to rename_log.csv (old name, new name, time)
>       so you can trace or undo it.
> 
> Dependencies: standard library, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 單據檔案資料夾

**2. 第一張工作表（名稱任意）**（參數 `--map`，可選）
- 先用 --make-template 產生，再填 Date、Vendor、Amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| File | 必填 | - |
| Date | 必填 | - |
| Vendor | 必填 | - |
| Amount | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--make-template` | `-` | - |
| `--map` | `-` | Excel with File, Date, Vendor, Amount |
| `--apply` | `-` | really rename (default = preview only) |

## 程式結構
- 函式 `def to_date(v)`（第 35 行）
- 函式 `def clean(s, max_len)`（第 49 行）
- 函式 `def make_template(folder)`（第 55 行）
- 函式 `def main()`（第 72 行）

## 執行方式
```powershell
python store/invoice_pdf/rename_receipts.py --folder <值> --make-template <值>
```
