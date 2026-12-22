# 稅期 / 月結死線提醒清單產生器

- **檔案路徑**：`store/automation/deadline_reminder.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：119 行 · 4988 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入本年度各客戶或部門嘅年結日與報稅死線，自動列出未來 30 日內到期任務並輸出文字/CSV 清單。

> **程式碼內註解（Docstring）**：
> Tax / month-end deadline list for the next N days (covers idea_deadline_reminder).
> 
> Input : a CSV you keep (UTF-8, Excel "CSV UTF-8" is fine) with columns
>           Client, Task, Due, Repeat, Owner, Done
>         Due    = yyyy-mm-dd (or dd/mm/yyyy)
>         Repeat = blank (one-off) | monthly | quarterly | yearly
>                  repeating tasks roll forward to the next date after today
>         Done   = Y once finished for the current period (rows with Y are
>                  skipped; clear it when the next period starts)
>         A starter file with common HK items is written by --make-sample.
>         Dates in the sample are EXAMPLES - always confirm against the
>         IRD / MPFA / Companies Registry notices for your clients.
> Output: list on screen sorted by due date, plus deadlines_<today>.csv
>         Overdue items are shown first.
> 
> Example
>     python deadline_reminder.py --make-sample            (creates deadlines.csv)
>     python deadline_reminder.py --file deadlines.csv --days 30
>     python deadline_reminder.py --file deadlines.csv --today 2026-12-01
> 
> Dependencies: standard library only

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 只收 CSV；Repeat＝monthly / quarterly / yearly；可以用 --make-sample 產生範本

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Client | 必填 | - |
| Task | 必填 | - |
| Due | 必填 | - |
| Repeat | 可選 | - |
| Owner | 可選 | - |
| Done | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `calendar`, `csv`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `deadlines.csv` | - |
| `--days` | `30` | - |
| `--today` | `-` | yyyy-mm-dd (default: today) |
| `--make-sample` | `-` | - |

## 程式結構
- 函式 `def parse_date(s)`（第 41 行）
- 函式 `def add_months(d, n)`（第 51 行）
- 函式 `def next_due(due, repeat, today)`（第 58 行）
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/automation/deadline_reminder.py --file <值> --days <值>
```
