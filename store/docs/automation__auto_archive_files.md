# 檔案自動按月份 / 類型歸檔

- **檔案路徑**：`store/automation/auto_archive_files.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：45 行 · 1593 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將指定資料夾（預設 workspace/data_in）內嘅檔案，按「修改年月 (YYYY-MM) / 副檔名」預覽或實際搬移整理到 data_out/archived，預設啟用模擬預覽模式，安全防誤搬。

> **程式碼內註解（Docstring）**：
> 檔案自動按月份 / 副檔名歸檔
> 預設為 dry 模式（只預覽唔實際搬檔），確認無誤再改用 move 模式複製歸檔到 data_out/archived。
> 依賴：標準庫

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 複製 / 歸檔檔案

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（必須）
- 處理成個 workspace/data_in，任何檔案，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `shutil.copy2()` 複製檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `shutil`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--mode` | `dry` | - |

## 程式結構
- 函式 `def main()`（第 16 行）

## 執行方式
```powershell
python store/automation/auto_archive_files.py --mode <值>
```
