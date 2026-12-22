# 資料庫歷史快照自動滾動清理

- **檔案路徑**：`store/database/snapshot_rotation.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：93 行 · 4234 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
保留最近 30 日同每月月底備份，自動整理舊快照。

> **程式碼內註解（Docstring）**：
> 資料庫歷史快照自動滾動清理 (covers py2_db_07)
> 
> Keeps: every snapshot from the last --keep-days days (default 30), plus the
> last snapshot of each month (month-end copy) for --keep-months months (default
> 24; 0 = keep all month-ends). Everything else is "old".
> 
> Input : --folder with backup files, --pattern (default "*.db"). The snapshot date
>         is read from the file name (20261219, 2026-12-19, 2026_12_19); files
>         without a date in the name use their last-modified date.
> Output: a plan printed on screen and saved as rotation_plan.csv in the folder:
>         file, date, KEEP / OLD and the reason.
>         Nothing is changed unless you add --apply. With --apply the OLD files
>         are MOVED into a sub-folder "_old_snapshots" (not deleted), so you can
>         check them and delete that folder yourself.
> 
> Example
>     python snapshot_rotation.py --folder D:\Backups\ledger
>     python snapshot_rotation.py --folder backups --pattern "ledger_*.db" --keep-days 14 --keep-months 12 --apply
> 
> Dependencies: none (pathlib, datetime are in the standard library)

**自動推斷主要動作**：
- 搬移 / 重新整理檔案

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 資料庫備份檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `shutil.move()` 搬移檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`, `shutil`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--pattern` | `*.db` | - |
| `--keep-days` | `30` | - |
| `--keep-months` | `24` | - |
| `--today` | `-` | YYYY-MM-DD (for testing) |
| `--apply` | `-` | move OLD files into _old_snapshots |

## 程式結構
- 函式 `def snap_date(p)`（第 33 行）
- 函式 `def main()`（第 43 行）

## 自動檢查注意點
- ⚠️ 會實際搬移檔案（`shutil.move`），執行前建議確認目標路徑。

## 執行方式
```powershell
python store/database/snapshot_rotation.py --folder <值> --pattern <值>
```
