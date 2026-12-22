# 大量交易壓力測試檔產生器

- **檔案路徑**：`store/database/uat_volume_csv.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：84 行 · 3046 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
分批寫出十萬至一百萬列 CSV 而唔佔滿記憶體，附列數同金額控制總數。

> **程式碼內註解（Docstring）**：
> 大量交易壓力測試檔產生器 (covers n300_py_023)
> 
> 分批寫出十萬至一百萬列 CSV 而唔佔滿記憶體，附列數同金額控制總數。
> 
> Input :
>     --rows       列數（預設 100000）
>     --customers  客戶數目（預設 1000）
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Volume.csv 同 UAT_Volume_control.json（列數、總額、SHA-256）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_volume_csv.py
> 
> Dependencies: 標準庫

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `q.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `json`, `os`, `pathlib`, `random`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rows` | `100000` | 列數 |
| `--customers` | `1000` | 客戶數目 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def out_path(out, src, name)`（第 34 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 46 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/database/uat_volume_csv.py --rows <值> --customers <值>
```
