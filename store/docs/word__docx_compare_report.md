# 兩份 Word 文件文字差異比對報告

- **檔案路徑**：`store/word/docx_compare_report.py`
- **分類**：📝 Word / 文件
- **規模**：121 行 · 5432 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸出 HTML/MD 紅綠差異報告，快速睇到改咗邊句條款。

> **程式碼內註解（Docstring）**：
> 兩份 Word 文件文字差異比對報告 (covers py2_doc_07)
> 
> Input : --old v1.docx --new v2.docx. Paragraph and table text are compared
>         paragraph by paragraph, then word by word inside changed paragraphs
>         (character by character for Chinese).
>         --ignore-space treats differences in spaces only as no change.
> Output: --out report.html (default "<new name>_vs_<old name>.html"):
>           red strike-through = deleted, green underline = added,
>           unchanged paragraphs folded to keep the report short
>         and a Markdown summary .md next to it: counts of added, deleted and
>         changed paragraphs, with each changed paragraph in a list.
> 
> Example
>     python docx_compare_report.py --old agreement_v1.docx --new agreement_v2.docx
>     python docx_compare_report.py --old a.docx --new b.docx --out changes.html --ignore-space
> 
> Dependencies: python-docx (difflib is in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--old`，必須）
- 舊版 .docx

**2. 唔係工作表**（參數 `--new`，必須）
- 新版 .docx

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案
- `write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `difflib`, `html`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | - |
| `--new` | `-` | - |
| `--ignore-space` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def paras(path)`（第 30 行）
- 函式 `def tokens(s)`（第 47 行）
- 函式 `def inline_diff(a, b)`（第 51 行）
- 函式 `def main()`（第 65 行）

## 執行方式
```powershell
python store/word/docx_compare_report.py --old <值> --new <值>
```
