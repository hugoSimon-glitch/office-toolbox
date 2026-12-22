# 批量建立 Outlook 追數 / 月結提醒草稿

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Outlook_DraftReminder` |
| 檔案路徑 | `store/export/mod_Outlook_DraftReminder.bas` |
| 分類 | PDF / 列印 / Email (`export`) |
| 狀態 | `ready` |
| 行數 | 58 行 |
| 品質評分 | **100 / 100** |
| 標籤 | Outlook, Email, Draft, 追數, Reminder, Export |

## 功能簡介
讀取表格內 To / CC / Subject / Body / Attachment 欄位，批量建立 Outlook 草稿 (.Display / Save)，安全唔會誤發。

## 自動偵測：呢個 VBA 做緊乜
- 掃描資料夾內符合條件嘅檔案
- 連接 Microsoft Outlook 建立電郵草稿
- 只儲存為 Outlook Drafts 草稿，唔會直接寄出（較安全）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中工作表 (ActiveSheet)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Outlook_Create_Drafts_FromSheet` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/export/mod_Outlook_DraftReminder.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。