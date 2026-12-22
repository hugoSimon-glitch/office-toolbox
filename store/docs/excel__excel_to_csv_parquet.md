# Excel 大型檔案轉輕量 Parquet/CSV

- **檔案路徑**：`store/excel/excel_to_csv_parquet.py`
- **分類**：📊 Excel / 對數
- **規模**：100 行 · 4195 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
加速讀取十萬行級報表，減少電腦開啟卡頓。

> **程式碼內註解（Docstring）**：
> Convert big Excel reports to light CSV / Parquet for fast re-use (covers py_xl_07).
> 
> Reading a 100k-row .xlsx takes long every time; reading the same data from
> Parquet or CSV takes a fraction. Convert once, then point your scripts
> (pd.read_parquet / pd.read_csv) at the converted file.
> 
> Input : one .xlsx/.xlsm/.xls file, or --folder (every Excel file in it)
>         all sheets, or --sheet NAME
> Output: next to each file (or in --out-dir):
>           <file>__<sheet>.parquet  (needs pyarrow or fastparquet)
>           <file>__<sheet>.csv      (UTF-8 with BOM, opens cleanly in Excel)
>         --format csv | parquet | both (default: parquet if available, else csv)
>         Prints rows, columns, size before / after and load time.
> Codes like 00123 are read as text (--text-cols "Account,Code") so leading
> zeros are not lost.
> 
> Example
>     python excel_to_csv_parquet.py --input gl_2026.xlsx
>     python excel_to_csv_parquet.py --folder exports --format csv --out-dir light
> 
> Dependencies: pandas (+ optional pyarrow for Parquet; CSV needs nothing else)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 任何工作表；可以用 --sheet 揀一張

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_csv()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--sheet` | `-` | - |
| `--format` | `-` | - |
| `--text-cols` | `-` | columns to keep as text, comma separated |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 33 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def has_parquet()`（第 38 行）
- 函式 `def convert(path, a, fmt)`（第 48 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/excel/excel_to_csv_parquet.py --input <值> --folder <值>
```
