# Word 文件圖片批量抽取另存資料夾

- **檔案路徑**：`store/word/docx_extract_images.py`
- **分類**：📝 Word / 文件
- **規模**：75 行 · 2808 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
無損解包 `.docx` 內所有嵌入式圖片至 `data_out`。

> **程式碼內註解（Docstring）**：
> Word 文件圖片批量抽取另存資料夾 (covers py2_doc_08)
> 
> A .docx is a zip file; its pictures are stored unchanged in word/media, so
> copying them out keeps full quality.
> 
> Input : --file one .docx (or .xlsx / .pptx, which work the same way) or
>         --folder of them.
> Output: pictures copied to --out-dir (default "data_out") / <document name> /
>         named <document name>_01.png, _02.jpg ... in the order Word stores them,
>         plus images_list.csv: document, picture file, size in KB.
>         Identical pictures used more than once are saved once.
> 
> Example
>     python docx_extract_images.py --file site_visit_report.docx
>     python docx_extract_images.py --folder reports --out-dir data_out
> 
> Dependencies: none (zipfile, pathlib are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word / Excel / PowerPoint 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- 檔案資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `p.write_bytes()` 輸出報表或檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `hashlib`, `pathlib`, `re`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--out-dir` | `data_out` | - |

## 程式結構
- 函式 `def natural(s)`（第 28 行）
- 函式 `def main()`（第 32 行）

## 執行方式
```powershell
python store/word/docx_extract_images.py --file <值> --folder <值>
```
