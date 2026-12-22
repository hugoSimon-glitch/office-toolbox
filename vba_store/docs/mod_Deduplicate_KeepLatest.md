# 智能去重（保留最新一筆並匯出重複紀錄）

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Deduplicate_KeepLatest` |
| 檔案路徑 | `store/cleaning/mod_Deduplicate_KeepLatest.bas` |
| 分類 | 資料清理 / 格式轉換 (`cleaning`) |
| 狀態 | `ready` |
| 行數 | 90 行 |
| 品質評分 | **90 / 100** |
| 標籤 | Deduplicate, 去重, Invoice, Audit Trail, Cleaning |

## 功能簡介
根據指定關鍵欄（如 Invoice No.）檢查重複，保留最尾一筆並將被移除嘅重複項另存去 Duplicates_Removed 工作表方便 Audit Trail。

## 自動偵測：呢個 VBA 做緊乜
- 使用 Dictionary 建立索引（適合高速核對、去重或分組）
- 自動新增工作表輸出結果
- 包含刪除動作（工作表或資料列），使用前請確認
- 執行時會彈出輸入框詢問參數（例如日期或欄位）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中工作表 (ActiveSheet)
- 操作對象為目前作用中活頁簿 (ActiveWorkbook)
- 偵測到直接引用工作表名稱：`Duplicates_Removed`

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Deduplicate_Keep_Latest` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ⚠️ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/cleaning/mod_Deduplicate_KeepLatest.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。