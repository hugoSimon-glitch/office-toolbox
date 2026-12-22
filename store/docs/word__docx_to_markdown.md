# Word 文件批量轉純文字 / Markdown

- **檔案路徑**：`store/word/docx_to_markdown.py`
- **分類**：📝 Word / 文件
- **規模**：124 行 · 4455 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將資料夾內 `.docx` 提取為乾淨 `.md`，方便貼俾 AI 摘要。

> **程式碼內註解（Docstring）**：
> Word 文件批量轉純文字 / Markdown (covers py2_doc_01)
> 
> Input : --folder of .docx files (sub-folders too with --recursive), or --file one .docx.
>         Old .doc files are not supported (save them as .docx first).
> Output: one .md (or .txt with --txt) per document in --out-dir (default "md_out"):
>           headings: Title -> #, Heading 1 -> ##, Heading 2 -> ### ...
>           bold / italic and hyperlinks kept, bulleted and numbered lists -> "-" / "1.",
>           tables -> Markdown tables, in the same order as in the document.
>         Headers, footers, text boxes and tracked-change history are not included.
>         A summary line per file shows paragraphs, tables and characters.
> 
> Example
>     python docx_to_markdown.py --folder contracts
>     python docx_to_markdown.py --file report.docx --out-dir for_ai --txt
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

**2. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `dest.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--recursive` | `-` | - |
| `--txt` | `-` | plain text instead of Markdown |
| `--out-dir` | `md_out` | - |

## 程式結構
- 函式 `def runs_md(p, plain)`（第 28 行）
- 函式 `def para_md(p, plain, counters)`（第 49 行）
- 函式 `def table_md(t, plain)`（第 69 行）
- 函式 `def convert(path, plain)`（第 80 行）
- 函式 `def main()`（第 96 行）

## 執行方式
```powershell
python store/word/docx_to_markdown.py --folder <值> --file <值>
```
