# 自動產生假測試數據填入 SQLite

- **檔案路徑**：`store/database/fake_test_data.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：133 行 · 7420 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
建立匿名化假發票/客戶資料，方便放心測試同俾 AI 改碼。

> **程式碼內註解（Docstring）**：
> 自動產生假測試數據填入 SQLite (covers py2_db_03)
> 
> Makes a database of made-up customers, suppliers, invoices, invoice lines and
> payments, so you can test scripts or show a database to an AI tool without real
> client data. Every name, phone, address and number is invented; nothing is
> taken from real records. The same --seed always gives the same data.
> 
> Input : options only
>           --db        output file (default fake_accounts.db; must not exist
>                       unless you add --overwrite)
>           --customers --suppliers --invoices  how many of each
>           --start / --end  invoice date range
>           --seed      random seed (default 42)
> Output: SQLite file with tables customers, suppliers, invoices, invoice_lines,
>         payments (with foreign keys), and a view v_ar_open (unpaid balance per
>         invoice). Some invoices are part-paid or unpaid on purpose, a few
>         payments are late, and about 1% of invoices are exact duplicates, so
>         checks like aging and duplicate detection have something to find.
> 
> Example
>     python fake_test_data.py
>     python fake_test_data.py --db demo.db --customers 200 --invoices 5000 --seed 7 --overwrite
> 
> Dependencies: none (sqlite3, random are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `random`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `fake_accounts.db` | - |
| `--customers` | `50` | - |
| `--suppliers` | `20` | - |
| `--invoices` | `500` | - |
| `--start` | `2026-01-01` | - |
| `--end` | `2026-12-31` | - |
| `--seed` | `42` | - |
| `--overwrite` | `-` | - |

## 程式結構
- 函式 `def company(rng)`（第 43 行）
- 函式 `def phone(rng)`（第 47 行）
- 函式 `def main()`（第 51 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`p.unlink`），請小心使用。

## 執行方式
```powershell
python store/database/fake_test_data.py --db <值> --customers <值>
```
