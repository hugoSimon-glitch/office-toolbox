# 按指定欄位自動拆分工作表 (如 Department / Vendor)

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Split_ByColumn` |
| 檔案路徑 | `store/files/mod_Split_ByColumn.bas` |
| 分類 | 合併 / 拆分檔案 (`files`) |
| 狀態 | `ready` |
| 行數 | 94 行 |
| 品質評分 | **90 / 100** |
| 標籤 | Split, 拆分, Department, Vendor, AutoFilter |

## 功能簡介
讀取指定欄位嘅所有唯一值，為每個值建立一張獨立工作表並複製標題同對應資料列（自動清理非法工作表字元）。

## 自動偵測：呢個 VBA 做緊乜
- 使用 Dictionary 建立索引（適合高速核對、去重或分組）
- 自動新增工作表輸出結果
- 包含刪除動作（工作表或資料列），使用前請確認
- 使用 AutoFilter 篩選資料
- 執行時會彈出輸入框詢問參數（例如日期或欄位）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中工作表 (ActiveSheet)
- 操作對象為目前作用中活頁簿 (ActiveWorkbook)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Split_Sheet_By_Column` | （無） |
| Private | Function | `SanitizeSheetName` | `ByVal s As String` |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ⚠️ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/files/mod_Split_ByColumn.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。