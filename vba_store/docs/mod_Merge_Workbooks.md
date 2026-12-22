# 批量合併資料夾內多個 Excel 檔案

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Merge_Workbooks` |
| 檔案路徑 | `store/files/mod_Merge_Workbooks.bas` |
| 分類 | 合併 / 拆分檔案 (`files`) |
| 狀態 | `ready` |
| 行數 | 88 行 |
| 品質評分 | **100 / 100** |
| 標籤 | Merge, 合併, Consolidation, Multi-file, Folder |

## 功能簡介
彈出資料夾選擇視窗，將入面所有 .xlsx / .xls / .xlsm 嘅第一張工作表合併去新工作表，並自動加上來源檔名欄位。

## 自動偵測：呢個 VBA 做緊乜
- 彈出資料夾/檔案選擇視窗俾用戶揀路徑
- 開啟並讀取外部 Excel 檔案
- 掃描資料夾內符合條件嘅檔案
- 自動新增工作表輸出結果
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中活頁簿 (ActiveWorkbook)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Merge_All_Workbooks_In_Folder` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/files/mod_Merge_Workbooks.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。