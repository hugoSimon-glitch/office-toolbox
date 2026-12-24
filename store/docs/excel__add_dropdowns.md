# 動態下拉選單 (Data Validation) 批量加入

- **檔案路徑**：`store/excel/add_dropdowns.py`
- **分類**：📊 Excel / 對數
- **規模**：112 行 · 4808 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
為輸入範本嘅科目或部門欄位自動套用標準下拉清單。

> **程式碼內註解（Docstring）**：
> 動態下拉選單 Data Validation 批量加入 (covers py2_xl_05)
> 
> Input : --file input template (.xlsx), and the lists, either
>           a sheet in the same file (default "Lists"): each column is one list,
>           row 1 = list name, e.g. "Accounts", "Departments", "Tax Codes"
>           or --lists-file another Excel file laid out the same way (the lists are
>           copied into a hidden "Lists" sheet in the output)
>         and one --rule per range:  "Sheet!C2:C500=Accounts"
>         (whole column without a sheet name: "C2:C500=Accounts" uses the first sheet)
>         --strict blocks typing anything not in the list (default: warning only).
> Output: copy of the template (--out, default "<name>_dropdowns.xlsx") with
>         a named range for each list (e.g. LIST_Accounts) sized to the list, so
>         you can add items by extending the Lists column and the named range,
>         and the drop-down on each rule's range with an input hint and error alert.
> 
> Example
>     python add_dropdowns.py --file je_template.xlsx --rule "JE!C2:C1000=Accounts" --rule "JE!D2:D1000=Departments"
>     python add_dropdowns.py --file claim_form.xlsx --lists-file master_lists.xlsx --rule "B5:B50=Expense Types" --strict
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 要加下拉選單嘅活頁簿；套用範圍用 --rule 指定，例如 Sheet1!C2:C500=Accounts

**2. Lists**（參數 `--file`，同其他來源揀一樣）
- 每欄一個清單，第 1 列係清單名；工作表名用 --lists-sheet 改；填咗 --lists-file 就唔使

**3. Lists（冇呢張就用第一張）**（參數 `--lists-file`，同其他來源揀一樣）
- 清單放喺另一個檔案先需要，格式同上

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--lists-sheet` | `Lists` | - |
| `--lists-file` | `-` | - |
| `--rule` | `-` | "Sheet!C2:C500=ListName" |
| `--strict` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 34 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def read_lists(ws)`（第 39 行）
- 函式 `def add_name(wb, name, ref)`（第 54 行）
- 函式 `def main()`（第 61 行）

## 執行方式
```powershell
python store/excel/add_dropdowns.py --file <值> --lists-sheet <值>
```
