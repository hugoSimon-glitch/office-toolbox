# 雙語 (中/英) 合約段落並排對照表

- **檔案路徑**：`store/word/bilingual_side_by_side.py`
- **分類**：📝 Word / 文件
- **規模**：143 行 · 5564 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取兩份語言版本 Word，自動排成左右對照兩欄表格。

> **程式碼內註解（Docstring）**：
> 雙語 中/英 合約段落並排對照表 (covers py2_doc_04)
> 
> Input : --left  English version .docx, --right Chinese version .docx
>         Paragraphs are paired in order. Two ways to pair:
>           --by order    (default) the n-th paragraph with the n-th paragraph
>           --by number   pair by clause numbers at the start of a paragraph
>                         ("1.", "1.2", "(a)", "第一條", "第1條", "Clause 3"),
>                         with unnumbered paragraphs kept in order after them
>         Empty paragraphs are skipped; table text is included row by row.
> Output: .docx (--out) in landscape with a 2-column table (left | right),
>         header row repeated on each page, and a third narrow column "Check"
>         marked "?" where one side is missing or the clause numbers differ.
>         A summary line shows how many paragraphs each side had.
> 
> Example
>     python bilingual_side_by_side.py --left agreement_en.docx --right agreement_tc.docx
>     python bilingual_side_by_side.py --left en.docx --right tc.docx --by number --out compare.docx
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--left`，必須）
- 英文版 .docx

**2. 唔係工作表**（參數 `--right`，必須）
- 中文版 .docx

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--left` | `-` | - |
| `--right` | `-` | - |
| `--by` | `order` | - |
| `--left-title` | `English` | - |
| `--right-title` | `中文` | - |
| `--out` | `side_by_side.docx` | - |

## 程式結構
- 函式 `def cn_to_int(s)`（第 34 行）
- 函式 `def clause_no(text)`（第 47 行）
- 函式 `def paragraphs(path)`（第 61 行）
- 函式 `def pair(left, right, by)`（第 78 行）
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/word/bilingual_side_by_side.py --left <值> --right <值>
```
