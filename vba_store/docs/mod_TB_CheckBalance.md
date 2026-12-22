# Trial Balance (TB) 借貸平衡檢查

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_TB_CheckBalance` |
| 檔案路徑 | `store/closing/mod_TB_CheckBalance.bas` |
| 分類 | 月結 / 報表整理 (`closing`) |
| 狀態 | `ready` |
| 行數 | 64 行 |
| 品質評分 | **100 / 100** |
| 標籤 | TB, Trial Balance, 月結, 借貸平衡, Check |

## 功能簡介
自動計算 TB 嘅 Debit 同 Credit 總額及差額，並檢查單欄式 Amount 總和是否歸零（支援浮點誤差容忍）。

## 自動偵測：呢個 VBA 做緊乜
- 完成或出錯時彈出訊息提示
- 使用 Round / CCur 避免財務浮點數誤差
- 操作對象為目前作用中工作表 (ActiveSheet)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `TB_Check_Balance` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/closing/mod_TB_CheckBalance.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。