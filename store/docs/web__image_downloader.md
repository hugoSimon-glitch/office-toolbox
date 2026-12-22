# 網頁圖片批量下載與自動分類

- **檔案路徑**：`store/web/image_downloader.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：177 行 · 6951 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開網頁圖片並按尺寸或格式整理到資料夾。

> **程式碼內註解（Docstring）**：
> 網頁圖片批量下載與自動分類 (covers py2_scr_04)
> 
> Input : --url a public page (robots.txt is checked; no login), or --file a saved page
>         with --base-url for relative links. Options: --min-kb (skip small icons),
>         --types (jpg,png,gif,webp,svg), --max (number of images).
>         Only download images you are allowed to reuse.
> Output: images saved under --out-dir, sorted into sub-folders
>           <format>/<size class>/   size class from pixel width:
>           small (< 400 px), medium (400-1199 px), large (>= 1200 px), unknown
>         plus "images_index.csv": file, source URL, format, width, height, KB.
>         The largest image in a srcset is taken. Duplicate files (same bytes) are skipped.
> 
> Example
>     python image_downloader.py --url "https://<public page>" --out-dir images
>     python image_downloader.py --url "https://<public page>" --types jpg,png --min-kb 30 --max 50
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `p.write_bytes()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `hashlib`, `pathlib`, `re`, `struct`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--base-url` | `-` | - |
| `--out-dir` | `images` | - |
| `--types` | `jpg,jpeg,png,gif,webp,svg` | - |
| `--min-kb` | `5` | - |
| `--max` | `200` | - |
| `--pause` | `1.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 52 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def image_size(b)`（第 64 行） — Return (format, width, height) from the file header; no extra libraries.
- 函式 `def size_class(w)`（第 101 行）
- 函式 `def best_src(img, base)`（第 107 行）
- 函式 `def main()`（第 125 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/image_downloader.py --url <值> --file <值>
```
