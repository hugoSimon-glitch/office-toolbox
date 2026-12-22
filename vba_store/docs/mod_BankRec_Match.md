# Bank Rec 自動金額核對 (1-to-1)

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_BankRec_Match` |
| 檔案路徑 | `store/reconciliation/mod_BankRec_Match.bas` |
| 分類 | 核對數 / 對賬 (`reconciliation`) |
| 狀態 | `ready` |
| 行數 | 115 行 |
| 品質評分 | **100 / 100** |
| 標籤 | Bank Rec, 對賬, 核對數, Reconciliation, Dictionary |

## 功能簡介
比對 Bank Statement 同 GL 兩張工作表嘅金額（支援正負誤差容忍度），自動標記 Matched / Unmatched 並輸出核對摘要。

## 自動偵測：呢個 VBA 做緊乜
- 使用 Dictionary 建立索引（適合高速核對、去重或分組）
- 完成或出錯時彈出訊息提示
- 使用 Round / CCur 避免財務浮點數誤差
- 操作對象為目前作用中活頁簿 (ActiveWorkbook)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `BankRec_AutoMatch_ByAmount` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/reconciliation/mod_BankRec_Match.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。