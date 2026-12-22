# 多份 Word 文件自動合併成一本

- **檔案路徑**：`store/word/merge_word_docs.py`
- **分類**：📝 Word / 文件
- **規模**：81 行 · 3267 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按檔名順序合併多個 `.docx`（保留段落與換頁）。

> **程式碼內註解（Docstring）**：
> Merge several Word files into one document, in file-name order (covers py_doc_04).
> 
> Input : --folder (all .docx, sorted by name - number them 01_, 02_ ... to
>         control the order) or --files a.docx b.docx c.docx
> Output: merged .docx. Each file starts on a new page (--no-page-break to
>         run them on). Paragraphs, tables, pictures, bold/italic, styles that
>         exist in the first document are kept.
> Limits of python-docx (check the result):
>   * headers / footers and page setup come from the FIRST file only
>   * numbering (bullets / numbered lists) may restart or change style
>   * styles that exist only in later files fall back to the first file's
>   * comments, footnotes and charts in later files are not carried over
> For a perfect merge use Word: Insert > Object > Text from File.
> 
> Example
>     python merge_word_docs.py --folder board_pack --out Board_Pack_Dec2026.docx
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾，按檔名次序

**2. 唔係工作表**（參數 `--files`，同其他來源揀一樣）
- 指定 Word 檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `copy`, `io`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--files` | `-` | - |
| `--out` | `Merged.docx` | - |
| `--no-page-break` | `-` | - |

## 程式結構
- 函式 `def append_doc(master, sub, page_break)`（第 31 行）
- 函式 `def main()`（第 60 行）

## 執行方式
```powershell
python store/word/merge_word_docs.py --folder <值> --files <值>
```
