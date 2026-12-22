# 香港利得稅（兩級制 8.25% / 16.5%）試算表

- **檔案路徑**：`store/tax_finance/hk_profits_tax.py`
- **分類**：💰 稅務 / 財務
- **規模**：113 行 · 5323 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入應評稅利潤及法團/非法團類型，自動按香港利得稅兩級制計算首 200 萬及餘額稅款（可自訂寬減上限）。

> **程式碼內註解（Docstring）**：
> Hong Kong profits tax estimate - two-tiered rates (covers idea_hk_tax_estimate).
> 
> Rates (IRD two-tiered profits tax FAQ, checked Dec 2026):
>     Corporation        : 8.25% on the first HK$2,000,000, 16.5% on the rest
>     Unincorporated     : 7.5%  on the first HK$2,000,000, 15%   on the rest
>     Connected entities : only ONE nominated entity of the group may use the
>                          lower tier - use --no-two-tier for the others.
>     Partnerships       : the HK$2M threshold is shared by profit-sharing ratio
>                          (--threshold lets you enter the partner's share).
> One-off tax reduction: set by each year's Budget (e.g. YA 2024/25 was 100%
> capped at HK$1,500). Pass --reduction-pct / --reduction-cap for the year you
> are estimating; the default is no reduction. Check the IRD site for the year.
> 
> Only an estimate: no loss set-off, no provisional tax, no other reliefs.
> 
> Examples
>     python hk_profits_tax.py 3500000
>     python hk_profits_tax.py 3500000 --type unincorporated
>     python hk_profits_tax.py 1800000 --reduction-pct 100 --reduction-cap 1500
>     python hk_profits_tax.py 900000 --no-two-tier
>     python hk_profits_tax.py --csv entities.csv     (columns: name,profit,type)
> 
> Dependencies: standard library only

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--csv`，可選）
- 只有批量計算先需要，只收 CSV；type＝corporation / unincorporated

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| name | 必填 | - |
| profit | 必填 | - |
| type | 可選 | - |
| two_tier | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `profit` | `-` | assessable profits (HK$) |
| `--type` | `corporation` | - |
| `--no-two-tier` | `-` | connected entity not nominated |
| `--threshold` | `-` | e.g. partner's share of 2,000,000 |
| `--reduction-pct` | `0.0` | one-off reduction %% for the year |
| `--reduction-cap` | `0.0` | cap of the reduction (HK$) |
| `--csv` | `-` | batch: CSV with columns name,profit,type[,two_tier] |
| `--out` | `-` | write batch results to this CSV |

## 程式結構
- 函式 `def estimate(profit, kind, two_tier, threshold, reduction_pct, reduction_cap)`（第 37 行）
- 函式 `def show(name, r)`（第 60 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/tax_finance/hk_profits_tax.py profit <值> --type <值>
```
