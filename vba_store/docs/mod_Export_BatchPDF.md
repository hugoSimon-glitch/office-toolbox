# 批量匯出每張工作表為獨立 PDF

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Export_BatchPDF` |
| 檔案路徑 | `store/export/mod_Export_BatchPDF.bas` |
| 分類 | PDF / 列印 / Email (`export`) |
| 狀態 | `ready` |
| 行數 | 66 行 |
| 品質評分 | **100 / 100** |
| 標籤 | PDF, Export, 匯出, Batch, 列印 |

## 功能簡介
將目前活頁簿所有可見工作表，逐一按 A4 橫向一頁闊設定匯出成 PDF 至指定資料夾，檔名自動附日期。

## 自動偵測：呢個 VBA 做緊乜
- 彈出資料夾/檔案選擇視窗俾用戶揀路徑
- 匯出工作表為 PDF 檔案
- 調整列印版面設定（例如 A4 / 橫向 / 一頁闊）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中活頁簿 (ActiveWorkbook)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Export_All_VisibleSheets_To_PDF` | （無） |
| Private | Function | `CleanFileName` | `ByVal s As String` |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/export/mod_Export_BatchPDF.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。