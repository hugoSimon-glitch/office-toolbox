# 香港薪俸稅 (Salaries Tax) 標準/累進稅試算

- **檔案路徑**：`store/tax_finance/hk_salaries_tax.py`
- **分類**：💰 稅務 / 財務
- **規模**：114 行 · 5908 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
同時計算累進稅率與標準稅率，自動揀選較低應繳稅額。

> **程式碼內註解（Docstring）**：
> 香港薪俸稅 標準稅率 vs 累進稅率試算 (covers py2_acc_04)
> 
> Rates and allowances for year of assessment 2024/25 and 2025/26 (same figures),
> checked against IRD "A Brief Guide to Taxes" 2025/26 and IRD PAM 38 on 2026-12-19:
>   Progressive: 2% / 6% / 10% / 14% on each HK$50,000 band, 17% on the remainder
>   Standard rate: 15% on first HK$5,000,000 of net income, 16% on the rest
>   Basic 132,000; married 264,000; single parent 132,000; child 130,000 each
>   (+130,000 in year of birth); dependent parent/grandparent 60+ 50,000
>   (55-59: 25,000), same again if living with you; personal disability 75,000;
>   disabled dependant 75,000 each. MPF mandatory contribution deduction cap 18,000.
>   One-off tax reduction: the IRD guide gives 2024/25 as 100% capped at 1,500;
>   2025/26 is not stated there, so the default here is no reduction.
>   Change --reduction-pct / --reduction-cap when the budget announces one.
> Tax payable = lower of progressive tax and standard-rate tax, less reduction.
> 
> Input : command-line figures (standard library only, no input file)
>           income                  assessable income for the year
>           --mpf                   your mandatory MPF contributions (capped 18,000)
>           --deductions            other allowable deductions total (e.g. SEE,
>                                   donations, home loan interest), already capped
>           --married --children N --newborn N --parents60 N --parents60-live N
>           --parents55 N --parents55-live N --single-parent --disabled
>           --disabled-dependants N
> Output: printed calculation; --csv also saves it as a CSV file.
> 
> Example
>     python hk_salaries_tax.py 680000 --mpf 18000
>     python hk_salaries_tax.py 1200000 --mpf 18000 --married --children 2 --parents60-live 1 --csv tax.csv
> 
> Dependencies: none (standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得（--csv 係輸出檔）

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `income` | `-` | - |
| `--mpf` | `0` | - |
| `--deductions` | `0` | - |
| `--married` | `-` | married person's allowance (spouse has no income / joint) |
| `--single-parent` | `-` | - |
| `--children` | `0` | - |
| `--newborn` | `0` | - |
| `--parents60` | `0` | - |
| `--parents60-live` | `0` | 60+ and living with you |
| `--parents55` | `0` | - |
| `--parents55-live` | `0` | - |
| `--disabled` | `-` | - |
| `--disabled-dependants` | `0` | - |
| `--reduction-pct` | `0` | one-off reduction %% (2025/26: not announced) |
| `--reduction-cap` | `0` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def progressive(nci)`（第 45 行）
- 函式 `def standard(net_income)`（第 54 行）
- 函式 `def main()`（第 59 行）

## 執行方式
```powershell
python store/tax_finance/hk_salaries_tax.py income <值> --mpf <值>
```
