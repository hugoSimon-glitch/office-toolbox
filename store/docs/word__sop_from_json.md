# 報表 FAQ / SOP 手冊自動由 JSON 生成 Word

- **檔案路徑**：`store/word/sop_from_json.py`
- **分類**：📝 Word / 文件
- **規模**：167 行 · 7371 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
維護結構化步驟清單，一鍵輸出排版統一嘅員工 SOP。

> **程式碼內註解（Docstring）**：
> 報表 FAQ / SOP 手冊自動由 JSON 生成 Word (covers py2_doc_09)
> 
> You keep the procedure as a JSON file; the script lays it out the same way
> every time.
> 
> Input : --json sop.json. Make a starter file with --sample. Structure:
>           {
>             "title": "Month-End Closing SOP", "company": "ABC Limited",
>             "owner": "Finance", "version": "1.0", "effective": "2027-01-01",
>             "purpose": "...", "scope": "...",
>             "sections": [
>               {"heading": "Bank reconciliation",
>                "steps": [
>                  {"step": "Download bank statements", "who": "AP clerk", "when": "WD1",
>                   "detail": "...", "tip": "...", "warning": "...", "check": "..."}
>                ],
>                "faq": [{"q": "...", "a": "..."}]}
>             ],
>             "history": [{"version": "1.0", "date": "2026-12-20", "by": "Hugo", "change": "First issue"}]
>           }
> Output: .docx (--out, default "<title>.docx") with a title block and document
>         control table (owner, version, effective date), purpose and scope,
>         each section as Heading 1 with a steps table (No., step, who, when,
>         details), tips, warnings in a shaded box, a sign-off checklist (☐),
>         FAQ as question and answer, and the version history at the end.
> 
> Example
>     python sop_from_json.py --sample > month_end_sop.json
>     python sop_from_json.py --json month_end_sop.json
>     python sop_from_json.py --json ap_sop.json --out AP_SOP_v2.docx
> 
> Dependencies: python-docx (json is in the standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--json`，必須）
- SOP JSON 檔；可以用 --sample 產生範本

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `json`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--json` | `-` | - |
| `--sample` | `-` | print a starter JSON |
| `--out` | `-` | - |

## 程式結構
- 函式 `def shade(cell, color)`（第 61 行）
- 函式 `def kv_table(doc, pairs)`（第 70 行）
- 函式 `def box(doc, label, text, color)`（第 81 行）
- 函式 `def main()`（第 91 行）

## 執行方式
```powershell
python store/word/sop_from_json.py --json <值> --sample <值>
```
