# Word 批量加上機密浮水印 / 頁尾免責聲明

- **檔案路徑**：`store/word/docx_watermark_footer.py`
- **分類**：📝 Word / 文件
- **規模**：107 行 · 5359 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統一為對外審閱文件加上頁首頁尾標籤與版本日期。

> **程式碼內註解（Docstring）**：
> Word 批量加上機密浮水印 / 頁尾免責聲明 (covers py2_doc_05)
> 
> Input : --folder of .docx files (or --file one file). Settings:
>           --watermark   diagonal text behind each page, e.g. "CONFIDENTIAL" or
>                         "DRAFT" ("" for none)
>           --header      text at the top right of every page (e.g. "Strictly Private")
>           --disclaimer  footer text (e.g. "For review only. Not for distribution.")
>           --version     version label; the footer shows "<version> | <date>"
> Output: copies in --out-dir (default "marked") with the same names; originals are
>         never changed. Every section of each document gets the header, footer and
>         watermark. Existing header / footer text is kept: the new lines are added
>         below it. The watermark is a standard Word text watermark (the same kind
>         as Design > Watermark), so it can be removed in Word later.
> 
> Example
>     python docx_watermark_footer.py --folder to_client --watermark "CONFIDENTIAL" --disclaimer "For discussion only." --version v1.2
>     python docx_watermark_footer.py --file report.docx --watermark DRAFT --header "Internal" --out-dir draft_copies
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
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--watermark` | `CONFIDENTIAL` | - |
| `--header` | `-` | - |
| `--disclaimer` | `-` | - |
| `--version` | `-` | - |
| `--out-dir` | `marked` | - |

## 程式結構
- 函式 `def esc(s)`（第 45 行）
- 函式 `def mark(path, out, a)`（第 49 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/word/docx_watermark_footer.py --folder <值> --file <值>
```
