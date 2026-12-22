# SQLite 資料庫自動備份與版本命名

- **檔案路徑**：`store/database/sqlite_backup.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：74 行 · 2839 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
安全建立帶日期戳記嘅 `.db` 備份檔並保留最近 N 份。

> **程式碼內註解（Docstring）**：
> Safe, dated SQLite backups that keep the last N copies (covers py_db_03).
> 
> Uses SQLite's own online backup API (sqlite3.Connection.backup), so the copy
> is consistent even if another program is writing to the database at the
> time - unlike a plain file copy. After the copy, PRAGMA integrity_check is
> run on the backup; a bad copy is deleted and the script exits with an error.
> 
> Backup name: <backup-dir>/<db name>_YYYYMMDD_HHMMSS.db
> --keep N    keeps the newest N backups of this database (default 14)
> --zip       also stores the backup zipped (shutil.make_archive) to save space
> 
> Example
>     python sqlite_backup.py --db finance.db
>     python sqlite_backup.py --db D:\data\ledger.db --backup-dir E:\backup --keep 30 --zip
> 
> Schedule it with Windows Task Scheduler (daily) for automatic backups.
> 
> Dependencies: sqlite3, shutil (standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `shutil`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--backup-dir` | `backup` | - |
| `--keep` | `14` | - |
| `--zip` | `-` | - |

## 程式結構
- 函式 `def main()`（第 30 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`dst_path.unlink`），請小心使用。
- ⚠️ 包含刪除檔案/資料夾操作（`old.unlink`），請小心使用。

## 執行方式
```powershell
python store/database/sqlite_backup.py --db <值> --backup-dir <值>
```
