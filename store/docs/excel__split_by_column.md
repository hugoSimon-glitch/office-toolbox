# 總表按部門 / 客戶自動分拆成多份獨立 Excel

- **檔案路徑**：`store/excel/split_by_column.py`
- **分類**：📊 Excel / 對數
- **規模**：100 行 · 4246 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將月結總表按 Department 或 Client 欄位自動拆開，每間公司/部門各自輸出一份 .xlsx 檔案，方便分別電郵發出。

> **程式碼內註解（Docstring）**：
> Split one master sheet into one .xlsx per department / client (covers idea_excel_split, py_xl_01).
> 
> Input : Excel/CSV master table; --by is the column to split on.
> Output: folder with <value>_<yyyymmdd>.xlsx for each distinct value, same
>         columns, header bold, frozen, auto width, amounts formatted.
>         A summary file _split_summary.csv (value, rows, file, total of --sum-col).
> 
> Example
>     python split_by_column.py --input month_end.xlsx --by Department --out-dir split
>     python split_by_column.py --input ar.xlsx --by Client --sum-col Amount --keep-formats
> 
> --keep-formats copies number formats / column widths from the master sheet
> (Excel input only; slower). Blank values go to "_Blank".
> Characters not allowed in file names are replaced with "_".
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 其他欄照輸出

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --by 填嘅欄名） | 必填 | `--by` |
| （你用 --sum-col 填嘅欄名） | 可選 | `--sum-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `part.to_excel()` 輸出報表或檔案
- `to_csv()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--by` | `-` | column to split on |
| `--out-dir` | `split_output` | - |
| `--sum-col` | `-` | optional amount column to total in the summary |
| `--keep-formats` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def safe(s)`（第 37 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/excel/split_by_column.py --input <值> --sheet <值>
```
