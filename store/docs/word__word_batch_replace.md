# Word 批量文字取代 (合約年度/公司名)

- **檔案路徑**：`store/word/word_batch_replace.py`
- **分類**：📝 Word / 文件
- **規模**：153 行 · 5823 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一次將資料夾內所有 `.docx` 指定字詞批量替換並另存。

> **程式碼內註解（Docstring）**：
> Find & replace in every .docx of a folder - contract year, company name ... (covers py_doc_05).
> 
> Pairs come from --pair "old=>new" (repeat the option) or from a 2-column
> Excel/CSV (--pairs-file, columns Find, Replace). Replacements keep the
> formatting of the text (bold, font) and also work when Word has split a
> word into several "runs". Body, tables, headers and footers are searched.
> Originals are NOT changed: results go to --out-dir (default
> <folder>/replaced) with the same file names, plus replace_log.csv with the
> count per file and pair.
> 
> Example
>     python word_batch_replace.py --folder contracts --pair "2025=>2026" --pair "ABC Limited=>ABC Holdings Limited"
>     python word_batch_replace.py --folder letters --pairs-file replace_list.xlsx --whole-word
> 
> Matching is case-sensitive by default (safer for legal names);
> --ignore-case relaxes it. --whole-word stops "2025" matching inside "20251".
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 檔資料夾

**2. 第一張工作表（名稱任意）**（參數 `--pairs-file`，同其他來源揀一樣）
- Excel 係按第 1、2 欄讀；唔用檔案可以改用 --pair

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Find | 必填 | - |
| Replace | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--pair` | `-` | - |
| `--pairs-file` | `-` | - |
| `--ignore-case` | `-` | - |
| `--whole-word` | `-` | - |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def iter_paragraphs(container)`（第 35 行）
- 函式 `def all_paragraphs(doc)`（第 44 行）
- 函式 `def replace_regex_in_paragraph(p, pattern, new)`（第 54 行） — Replace every match of pattern in p, keeping run formatting. Returns count.
- 函式 `def load_pairs(a)`（第 87 行）
- 函式 `def main()`（第 111 行）

## 執行方式
```powershell
python store/word/word_batch_replace.py --folder <值> --pair <值>
```
