# 修改前後畫面截圖差異標示

- **檔案路徑**：`store/automation/uat_image_diff.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：106 行 · 4056 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較同一畫面兩張截圖，圈出有改動位置並計算差異比例，可忽略指定時間區域。

> **程式碼內註解（Docstring）**：
> 修改前後畫面截圖差異標示 (covers n300_py_037)
> 
> 比較同一畫面兩張截圖，圈出有改動位置並計算差異比例，可忽略指定時間區域。
> 
> Input :
>     --before     修改前截圖檔（必填）
>     --after      修改後截圖檔（必填）
>     --ignore     忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置
>     --tolerance  顏色差幾多先當有改動（0 至 255）（預設 20）
> Output:
>     UAT_Image_Diff.png，左邊係舊圖，右邊係新圖並圈出改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_image_diff.py --before before.xlsx --after after.xlsx
> 
> Dependencies: openpyxl, Pillow, numpy

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--before`，必須）
- 修改前截圖

**2. 唔係工作表**（參數 `--after`，必須）
- 修改後截圖

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `numpy` — 數值運算與陣列計算
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--before` | `-` | 修改前截圖檔（必填） |
| `--after` | `-` | 修改後截圖檔（必填） |
| `--ignore` | `-` | 忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置 |
| `--tolerance` | `20` | 顏色差幾多先當有改動（0 至 255） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 45 行）
- 函式 `def main()`（第 89 行）

## 執行方式
```powershell
python store/automation/uat_image_diff.py --before <值> --after <值>
```
