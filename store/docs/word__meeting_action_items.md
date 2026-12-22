# 會議紀錄 Word 自動產生 Action Items 表

- **檔案路徑**：`store/word/meeting_action_items.py`
- **分類**：📝 Word / 文件
- **規模**：134 行 · 5707 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽取包含 TODO / 負責人 / 截止日嘅段落成待辦清單。

> **程式碼內註解（Docstring）**：
> Make an action-item list from Word meeting minutes (covers py_doc_07).
> 
> Picks up lines (paragraphs and table rows) that look like actions:
>   * start with or contain: Action, Action item, AI:, TODO, To do, Follow up,
>     Follow-up, 跟進, 待辦, 行動
>   * or table rows under a header that has "Action" / "跟進"
> From each line it tries to read:
>   * Owner  - "Owner: Peter", "Responsible: Peter", "負責人：陳生", "(Peter)",
>              "@Peter", or a table column called Owner / PIC / 負責
>   * Due    - "Due: 15/1/2027", "by 31 Jan 2027", "限期：2027-01-15", or a
>              Due / Deadline / 限期 column (day-first dates)
> Output: Excel (or CSV with --csv) with File, No., Action, Owner, Due, Source;
>         overdue items (due before --today) are marked.
>         --md also prints a Markdown checklist you can paste into Notion /
>         Teams / e-mail.
> 
> Example
>     python meeting_action_items.py --input "Minutes 2026-12-15.docx" --md
>     python meeting_action_items.py --folder minutes_2026 --out actions_2026.xlsx
> 
> Dependencies: python-docx, re (pandas used only to write Excel if installed)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 會議紀錄 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--today` | `-` | - |
| `--out` | `Action_Items.xlsx` | - |
| `--csv` | `-` | - |
| `--md` | `-` | - |

## 程式結構
- 函式 `def parse_date(s)`（第 39 行）
- 函式 `def owner_of(text)`（第 52 行）
- 函式 `def due_of(text)`（第 59 行）
- 函式 `def from_doc(path)`（第 64 行）
- 函式 `def main()`（第 96 行）

## 執行方式
```powershell
python store/word/meeting_action_items.py --input <值> --folder <值>
```
