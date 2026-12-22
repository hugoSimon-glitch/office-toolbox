# QR Code 批量產生標籤檔

- **檔案路徑**：`store/automation/qr_label_sheet.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：310 行 · 13099 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由資產或文件編號批量產生 QR Code，並排入可列印 Excel 標籤表。

> **程式碼內註解（Docstring）**：
> QR Code 批量產生標籤檔 (covers n300_py_138)
> 
> 由資產或文件編號批量產生 QR Code，並排入可列印 Excel 標籤表。
> 
> Input :
>     --data       清單，欄位：Code，可加 Label（必填）
>     --cols       每行幾多個標籤（預設 3）
>     --size       QR Code 大細（像素）（預設 110）
>     --prefix     加喺編號前面嘅文字，例如 https://example.com/asset/
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     QR_Labels.xlsx，A4 可列印標籤表；唔使安裝額外套件，每個內容最多約 210 個英文字
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python qr_label_sheet.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl, Pillow

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 清單，欄位：Code，可加 Label

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Code | 必填 | - |
| Label | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Code=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 清單，欄位：Code，可加 Label（必填） |
| `--cols` | `3` | 每行幾多個標籤 |
| `--size` | `110` | QR Code 大細（像素） |
| `--prefix` | `-` | 加喺編號前面嘅文字，例如 https://example.com/asset/ |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def gf_mul(x, y)`（第 122 行）
- 函式 `def ecc_bytes(data, n)`（第 130 行） — Reed-Solomon 糾錯碼。
- 函式 `def raw_bits(v)`（第 144 行）
- 函式 `def qr_matrix(text)`（第 152 行） — 文字轉 QR Code 黑白格（True 係黑），UTF-8 byte mode。
- 函式 `def run(a)`（第 251 行）
- 函式 `def main()`（第 291 行）

## 執行方式
```powershell
python store/automation/qr_label_sheet.py --data <值> --cols <值>
```
