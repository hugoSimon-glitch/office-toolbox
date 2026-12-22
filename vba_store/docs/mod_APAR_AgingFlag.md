# AP / AR 賬齡自動分組 (Aging Bucket)

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_APAR_AgingFlag` |
| 檔案路徑 | `store/reconciliation/mod_APAR_AgingFlag.bas` |
| 分類 | 核對數 / 對賬 (`reconciliation`) |
| 狀態 | `ready` |
| 行數 | 85 行 |
| 品質評分 | **100 / 100** |
| 標籤 | AP, AR, Aging, 賬齡, 對賬 |

## 功能簡介
根據 Cutoff Date 同 Invoice Date / Due Date 自動計算逾期日數，並填寫 0-30 / 31-60 / 61-90 / 90+ 賬齡區間。

## 自動偵測：呢個 VBA 做緊乜
- 執行時會彈出輸入框詢問參數（例如日期或欄位）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中工作表 (ActiveSheet)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `APAR_Calculate_Aging` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/reconciliation/mod_APAR_AgingFlag.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。