# Office Toolbox — 工具庫自動說明文件（中文版）

> 自動產生時間：`2026-12-22 14:59` · 共掃描 **275** 個 Python 工具 · 語法正常 **275/275** · 檢查提示 **30** 項

## 工具總覽表

| 分類 | 工具名稱 | 檔案 | 行數 | 第三方套件 | 狀態 |
| --- | --- | --- | ---: | --- | --- |
| ⚙️ 自動歸檔 / 提醒 | 檔案自動按月份 / 類型歸檔 | `store/automation/auto_archive_files.py` | 45 | 標準庫 | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 自動檢查 Python 用途並產生中文 MD | `store/automation/auto_doc_generator.py` | 33 | doc_analyzer | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 設定值環境比較 (UAT 對 PROD) | `store/automation/config_env_compare.py` | 215 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 稅期 / 月結死線提醒清單產生器 | `store/automation/deadline_reminder.py` | 119 | 標準庫 | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | EML 附件批量抽取與分類 | `store/automation/eml_extract_attachments.py` | 163 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 電郵 EML 檔批量整理成清單 | `store/automation/eml_index.py` | 163 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 資料夾重複檔案搜尋報告 | `store/automation/find_duplicate_files.py` | 151 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 資料夾結構前後快照比較 | `store/automation/folder_snapshot.py` | 209 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | CSV 介面檔規格驗證器 | `store/automation/iface_csv_check.py` | 280 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 介面重複傳送防護測試分析 | `store/automation/iface_duplicate_post.py` | 245 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 介面檔固定長度格式驗證器 | `store/automation/iface_fixed_width.py` | 270 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 介面傳送與接收數量核對 | `store/automation/iface_send_receive.py` | 223 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | XML 介面檔 XSD 驗證與摘要 | `store/automation/iface_xml_xsd.py` | 160 | lxml, openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 長路徑與非法檔名檢查 | `store/automation/path_name_check.py` | 128 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | QR Code 批量產生標籤檔 | `store/automation/qr_label_sheet.py` | 310 | PIL, openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 報表產生時間基準比較 | `store/automation/report_timing.py` | 238 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 測試資料敏感內容掃描 | `store/automation/sensitive_scan.py` | 181 | docx, openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 簽收文件齊備檢查 | `store/automation/signoff_docs_check.py` | 235 | docx, openpyxl, pandas, pypdf | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | UAT 文件版本齊全與命名檢查 | `store/automation/uat_doc_naming.py` | 220 | docx, openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 按測試編號自動建立證據資料夾 | `store/automation/uat_evidence_folders.py` | 134 | pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 證據缺漏檢查報告 | `store/automation/uat_evidence_gaps.py` | 217 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 證據檔案雜湊值清單（防改動） | `store/automation/uat_evidence_hash.py` | 208 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 證據包按模組壓縮與目錄產生 | `store/automation/uat_evidence_zip.py` | 145 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 修改前後畫面截圖差異標示 | `store/automation/uat_image_diff.py` | 106 | PIL, numpy | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 截圖敏感區域批量遮蓋 | `store/automation/uat_redact_screenshots.py` | 197 | PIL, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 截圖檔按個案步驟自動改名 | `store/automation/uat_rename_screenshots.py` | 236 | openpyxl, pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 測試資料重設包產生器 | `store/automation/uat_reset_pack.py` | 193 | pandas | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | ZIP 檔內容清單與批量搜尋 | `store/automation/zip_content_search.py` | 175 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 審計紀錄欄位完整度檢查 | `store/database/audit_trail_check.py` | 220 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 大型 CSV 分批轉入 SQLite 防爆記憶體 | `store/database/big_csv_to_sqlite.py` | 80 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | CSV 欄位型態與空值品質稽核 | `store/database/data_quality_audit.py` | 111 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | ERP 匯出檔差異同步 (Upsert) | `store/database/erp_upsert_sync.py` | 145 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 多份 Excel 批量匯入 SQLite 資料庫 | `store/database/excel_to_sqlite.py` | 105 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 自動產生假測試數據填入 SQLite | `store/database/fake_test_data.py` | 133 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | Excel 欄位對照規則匯入 DB 自動清洗 | `store/database/mapping_rules_import.py` | 146 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 客戶主檔 (Vendor/Customer Master) 模糊去重 | `store/database/master_fuzzy_dedupe.py` | 161 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 遷移前後控制總數核對 | `store/database/mig_control_totals.py` | 183 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 遷移日期格式日月倒轉偵測 | `store/database/mig_date_swap.py` | 277 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 切換日 Delta 資料核對 | `store/database/mig_delta_check.py` | 290 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 主從單據完整性核對 | `store/database/mig_header_lines.py` | 257 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 主檔遷移逐欄核對報告 | `store/database/mig_master_compare.py` | 279 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 遷移程式拒絕檔原因彙總 | `store/database/mig_reject_summary.py` | 208 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 多輪試遷移結果比較表 | `store/database/mig_round_compare.py` | 217 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 遷移抽樣核對表產生器 | `store/database/mig_sample_sheet.py` | 297 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 遷移後文字截斷偵測 | `store/database/mig_truncation.py` | 283 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 舊新編號對照表品質檢查 | `store/database/mig_xref_quality.py` | 219 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫重複主鍵 / 孤兒紀錄檢查 | `store/database/orphan_check.py` | 96 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 參數表改動前後追蹤 | `store/database/param_change_track.py` | 293 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫結構 (Schema) 自動產生中文 MD | `store/database/schema_to_markdown.py` | 93 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫歷史快照自動滾動清理 | `store/database/snapshot_rotation.py` | 93 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQL 語句批次執行器（讀 `.sql` 檔） | `store/database/sql_batch_runner.py` | 96 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQL 查詢耗時與效能記錄器 | `store/database/sql_query_timer.py` | 99 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 資料庫自動備份與版本命名 | `store/database/sqlite_backup.py` | 74 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 兩份 SQLite 資料庫差異比較工具 | `store/database/sqlite_db_compare.py` | 142 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 轉存 JSON / SQL Dump 匯出器 | `store/database/sqlite_export_json_sql.py` | 75 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 查詢結果一鍵匯出多表 Excel | `store/database/sqlite_query_to_excel.py` | 123 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 測試資料用量登記與防重用工具 | `store/database/uat_data_registry.py` | 151 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 正式資料抽樣並保留關聯關係 | `store/database/uat_sample_with_links.py` | 173 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 大量交易壓力測試檔產生器 | `store/database/uat_volume_csv.py` | 84 | 標準庫 | ✅ 正常 |
| 📊 Excel / 對數 | 動態下拉選單 (Data Validation) 批量加入 | `store/excel/add_dropdowns.py` | 112 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 金額大寫英文 / 繁體中文自動轉換欄 | `store/excel/amount_in_words.py` | 206 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 審批流程歷史核對 | `store/excel/approval_history_check.py` | 267 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 銀行存款餘額調節表 (Bank Rec Template) | `store/excel/bank_reconciliation.py` | 169 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 批量清理空格、全形字元與文字數字 | `store/excel/clean_text_numbers.py` | 107 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 兩份 Excel 欄位結構與數值差異比較 | `store/excel/compare_workbooks.py` | 135 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 跨月份歷史交易 SQL 快速對數 | `store/excel/cross_month_recon.py` | 122 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | 上線切換清單關鍵路徑計算 | `store/excel/cutover_critical_path.py` | 258 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 敏感資料匿名化工具 (Data Masking) | `store/excel/data_masking.py` | 172 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷帳齡與 SLA 逾期報告 | `store/excel/defect_aging_sla.py` | 224 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷預計關閉日期推算 | `store/excel/defect_close_forecast.py` | 210 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 每日缺陷趨勢與未關閉曲線 | `store/excel/defect_daily_trend.py` | 217 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 重複缺陷偵測 | `store/excel/defect_duplicates.py` | 195 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷熱點矩陣報告 | `store/excel/defect_heatmap.py` | 211 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 失敗個案未開缺陷檢查 | `store/excel/defect_missing_for_fails.py` | 202 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷描述完整度評分 | `store/excel/defect_quality_score.py` | 183 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷重開率分析 | `store/excel/defect_reopen_rate.py` | 225 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷重測清單按版本產生 | `store/excel/defect_retest_list.py` | 213 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷根本原因分類建議 | `store/excel/defect_root_cause.py` | 196 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷清單匯出檔標準化 | `store/excel/defect_standardize.py` | 216 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 缺陷狀態跳步檢查 | `store/excel/defect_status_jumps.py` | 219 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 供應商缺陷回覆檔對照更新 | `store/excel/defect_vendor_reply.py` | 203 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 批量加上/更新自動欄寬與凍結標題 | `store/excel/excel_autofit_freeze.py` | 136 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 批次填表機（一列資料一份表） | `store/excel/excel_batch_fill.py` | 202 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 多份 Excel 指定範圍快照存檔 | `store/excel/excel_cell_snapshot.py` | 233 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 問卷回收彙總與漏填檢查 | `store/excel/excel_form_collect.py` | 236 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 同列公式一致性檢查 | `store/excel/excel_formula_consistency.py` | 170 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 硬編碼數字公式檢查 | `store/excel/excel_hardcoded_numbers.py` | 156 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 隱藏工作表與隱藏資料稽核 | `store/excel/excel_hidden_audit.py` | 167 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 批量合併 Excel / CSV | `store/excel/excel_merger.py` | 49 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel / CSV 雙表對數 (Reconciliation) | `store/excel/excel_reconcile.py` | 86 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 檔案密碼保護與巨集清單 | `store/excel/excel_security_list.py` | 149 | lxml, openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 單一 Excel 檔案瘦身與格式垃圾清理 | `store/excel/excel_slim_cleanup.py` | 122 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 大型檔案轉輕量 Parquet/CSV | `store/excel/excel_to_csv_parquet.py` | 100 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 日期時間序列補齊 (填補缺失月份) | `store/excel/fill_missing_months.py` | 134 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 多層表頭 (Multi-header) 攤平工具 | `store/excel/flatten_multiheader.py` | 145 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 自動套用會計專業排版與條件格式 | `store/excel/format_accounting.py` | 106 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 跨工作表公式依賴關係清單 | `store/excel/formula_dependency_map.py` | 168 | lxml, openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 智能模糊比對 (Fuzzy Match 供應商名) | `store/excel/fuzzy_match_names.py` | 103 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | 上線後首日核對清單產生器 | `store/excel/golive_day1_checklist.py` | 205 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Intercompany 集團往來對帳表 | `store/excel/ic_recon.py` | 119 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 已離職與停用用戶權限覆核 | `store/excel/leaver_access_review.py` | 250 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 多工作表一鍵合併成單一總表 | `store/excel/merge_sheets.py` | 104 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 自動產生月度趨勢圖並嵌入 Excel | `store/excel/monthly_trend_chart.py` | 114 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 角色權限矩陣與系統匯出比較 | `store/excel/perm_matrix_compare.py` | 197 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 正面與負面權限個案自動產生 | `store/excel/perm_test_cases.py` | 197 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 多維度樞紐匯總 (Pivot Summary Generator) | `store/excel/pivot_summary.py` | 110 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 新舊報表數值自動比對 | `store/excel/report_diff.py` | 270 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 報表權限過濾結果核對 | `store/excel/report_role_filter.py` | 227 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 報表欄位規格符合度檢查 | `store/excel/report_spec_check.py` | 254 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 報表總數回溯交易明細核對 | `store/excel/report_total_trace.py` | 243 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描 | `store/excel/scan_formula_errors.py` | 99 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 工作表批量轉獨立 CSV (UTF-8 BOM) | `store/excel/sheets_to_csv.py` | 75 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 職責分離 (SoD) 衝突檢查 | `store/excel/sod_conflicts.py` | 201 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 總表按部門 / 客戶自動分拆成多份獨立 Excel | `store/excel/split_by_column.py` | 100 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 臨時權限到期與回收檢查 | `store/excel/temp_access_expiry.py` | 223 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 三方對數 (PO vs GRN vs Invoice) | `store/excel/three_way_match.py` | 134 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 培訓出席與測試資格核對 | `store/excel/training_check.py` | 205 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 測試帳戶準備狀況檢查 | `store/excel/uat_account_ready.py` | 227 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 按測試員能力與時間自動分派個案 | `store/excel/uat_assign_testers.py` | 209 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 故意錯誤資料包產生器（負面測試） | `store/excel/uat_bad_data_pack.py` | 247 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 邊界值個案自動產生器 | `store/excel/uat_boundary_cases.py` | 229 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 測試進度 Burndown 與預計完成日 | `store/excel/uat_burndown.py` | 232 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 測試個案品質檢查 (Lint) | `store/excel/uat_case_lint.py` | 195 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 需求清單自動展開成 UAT 測試個案骨架 | `store/excel/uat_case_skeleton.py` | 184 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 兩版測試個案差異報告 | `store/excel/uat_case_version_diff.py` | 209 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 變更請求影響範圍分析 | `store/excel/uat_change_impact.py` | 247 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 測試資料完整性預檢 | `store/excel/uat_data_precheck.py` | 209 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 月尾年尾日期邊界資料集 | `store/excel/uat_date_boundaries.py` | 127 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 決策表轉測試個案 | `store/excel/uat_decision_table.py` | 248 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 開始準則 (Entry Criteria) 檢查 | `store/excel/uat_entry_criteria.py` | 214 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 完成準則 (Exit Criteria) 評估 | `store/excel/uat_exit_criteria.py` | 247 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 供應商主檔假資料產生器 | `store/excel/uat_fake_vendors.py` | 114 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 個案反覆結果 (Flaky) 偵測 | `store/excel/uat_flaky_cases.py` | 210 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 多幣別測試交易與預期本位幣金額 | `store/excel/uat_fx_expected.py` | 195 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 測試結果與系統操作紀錄時間配對 | `store/excel/uat_match_system_log.py` | 211 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 測試執行紀錄由 CSV 匯入主表 | `store/excel/uat_merge_results.py` | 211 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Pairwise 組合測試個案產生器 | `store/excel/uat_pairwise_cases.py` | 200 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 風險為本測試優先次序計算 | `store/excel/uat_risk_priority.py` | 209 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 風險與問題登記分析 | `store/excel/uat_risk_register.py` | 231 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 多輪 UAT 結果比較報告 | `store/excel/uat_rounds_compare.py` | 211 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 由欄位規格表自動產生合規測試列 | `store/excel/uat_rows_from_spec.py` | 246 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 需求追蹤矩陣 (RTM) 覆蓋率檢查 | `store/excel/uat_rtm_coverage.py` | 196 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 排程依賴次序計算 | `store/excel/uat_schedule_order.py` | 216 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 相似測試個案偵測與合併建議 | `store/excel/uat_similar_cases.py` | 193 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 特殊字元與中英混合文字測試包 | `store/excel/uat_special_text.py` | 113 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 狀態流程轉換個案產生器 | `store/excel/uat_state_cases.py` | 201 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 用戶回饋問卷結果分析 | `store/excel/uat_survey_analysis.py` | 219 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 執行時間超出估時分析 | `store/excel/uat_time_overrun.py` | 207 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | UAT 銷售與採購交易鏈資料產生器 | `store/excel/uat_transaction_chain.py` | 128 | openpyxl, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 銀行月結單 PDF 自動提取交易轉 Excel | `store/invoice_pdf/bank_statement_pdf_to_excel.py` | 180 | openpyxl, pandas, pdfplumber | ✅ 正常 |
| 🧾 發票 / PDF | 重複發票 / 重複報銷自動偵測 | `store/invoice_pdf/duplicate_invoices.py` | 128 | openpyxl, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 圖片 / 單據相轉 PDF | `store/invoice_pdf/images_to_pdf.py` | 106 | PIL, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | 發票 / 開支明細彙總報表 | `store/invoice_pdf/invoice_csv_summary.py` | 74 | pandas | ✅ 正常 |
| 🧾 發票 / PDF | 發票 PDF 輸出內容核對 | `store/invoice_pdf/invoice_pdf_verify.py` | 256 | openpyxl, pandas, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | 批量產生標準發票 / 收據 Word 檔 | `store/invoice_pdf/invoice_receipt_generator.py` | 187 | docx, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 兩份 PDF 文字差異比較 | `store/invoice_pdf/pdf_compare.py` | 112 | openpyxl, pdfplumber, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 壓縮瘦身 | `store/invoice_pdf/pdf_compress.py` | 101 | PIL, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 抽頁 / 刪頁 / 每 N 頁拆分 | `store/invoice_pdf/pdf_extract_pages.py` | 113 | pypdf | ✅ 正常 |
| 🧾 發票 / PDF | SQLite 全文搜尋 (FTS5) 單據索引庫 | `store/invoice_pdf/pdf_fulltext_index.py` | 121 | pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 資料夾清單（頁數 / 密碼 / 掃描檢查） | `store/invoice_pdf/pdf_info.py` | 112 | openpyxl, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 合併（多份變一份） | `store/invoice_pdf/pdf_merge.py` | 92 | pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 加密 / 解除密碼 | `store/invoice_pdf/pdf_password.py` | 92 | pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 旋轉頁面 | `store/invoice_pdf/pdf_rotate.py` | 88 | pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 按 Excel 頁碼表拆分 | `store/invoice_pdf/pdf_split.py` | 103 | openpyxl, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 加浮水印 / 頁碼 | `store/invoice_pdf/pdf_stamp.py` | 146 | PIL, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 表格 / 文字轉 Excel | `store/invoice_pdf/pdf_to_excel.py` | 140 | openpyxl, pdfplumber, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | PDF 轉圖片 (PNG / JPG) | `store/invoice_pdf/pdf_to_images.py` | 95 | pypdf, pypdfium2 | ✅ 正常 |
| 🧾 發票 / PDF | 單據 / 發票檔案批量改名 (YYYYMMDD_供應商_金額) | `store/invoice_pdf/rename_receipts.py` | 147 | openpyxl | ✅ 正常 |
| 💰 稅務 / 財務 | 應計費用 (Accrual) 月底沖銷追蹤 | `store/tax_finance/accrual_reversal_tracker.py` | 101 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 應收 / 應付帳齡分析（AR / AP，可自訂欄位） | `store/tax_finance/aging_report.py` | 127 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 資料表異常數值偵測 (Z-Score / IQR) | `store/tax_finance/amount_anomaly_detect.py` | 131 | numpy, openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 審批額度邊界測試矩陣 | `store/tax_finance/approval_limit_cases.py` | 220 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 應收帳齡分析（AR 簡易版，自動讀 data_in） | `store/tax_finance/ar_aging_report.py` | 105 | pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 隨機抽樣工具 (Audit Sampling Generator) | `store/tax_finance/audit_sampling.py` | 177 | numpy, openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 銀行付款檔測試驗證器 | `store/tax_finance/bank_file_check.py` | 291 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Benford 首位數分布審計檢查 | `store/tax_finance/benford_check.py` | 231 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 損益兩平點 (Break-even) 敏感度分析 | `store/tax_finance/breakeven_sensitivity.py` | 116 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Budget vs Actual 預算差異分析表 | `store/tax_finance/budget_vs_actual.py` | 104 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 現金流預測準確度回顧 | `store/tax_finance/cash_forecast_review.py` | 223 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 期間關閉後入帳測試分析 | `store/tax_finance/closed_period_test.py` | 215 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 會計科目表 (COA) 健康檢查 | `store/tax_finance/coa_health_check.py` | 270 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 員工佣金 / 花紅階梯式計算器 | `store/tax_finance/commission_tiers.py` | 127 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 集團合併抵銷分錄試算 | `store/tax_finance/consolidation_elim.py` | 246 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 共用成本分攤計算器 | `store/tax_finance/cost_allocation.py` | 242 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 客戶付款行為評分表 | `store/tax_finance/customer_payment_score.py` | 231 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 遞延收入確認時間表 | `store/tax_finance/deferred_revenue.py` | 270 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 固定資產折舊計算表 (直線法 / 餘額遞減) | `store/tax_finance/depreciation_calc.py` | 57 | pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 單據編號連續性與重複測試 | `store/tax_finance/doc_number_check.py` | 231 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 壞帳撥備矩陣 (ECL 預期信用損失) | `store/tax_finance/ecl_provision_matrix.py` | 161 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 員工報銷單據合規檢查 | `store/tax_finance/expense_claim_check.py` | 144 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 期間費用異常變動解釋清單 | `store/tax_finance/expense_flux_review.py` | 230 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 常用財務比率快速計算器 | `store/tax_finance/financial_ratios.py` | 43 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 外幣餘額月底匯率重估 (FX Revaluation) | `store/tax_finance/fx_revaluation.py` | 111 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 香港利得稅（兩級制 8.25% / 16.5%）試算表 | `store/tax_finance/hk_profits_tax.py` | 113 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 香港薪俸稅 (Salaries Tax) 標準/累進稅試算 | `store/tax_finance/hk_salaries_tax.py` | 114 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | IFRS 16 租賃負債與使用權資產攤銷表 | `store/tax_finance/ifrs16_lease_schedule.py` | 170 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 存貨成本計算器 (FIFO / 加權平均) | `store/tax_finance/inventory_costing.py` | 156 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Journal Entry (JE) 借貸平衡檢查 | `store/tax_finance/je_balance_check.py` | 103 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 應計薪金與年假撥備計算 (Leave Provision) | `store/tax_finance/leave_provision.py` | 118 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 簡易記帳 SQLite CLI / CSV 雙向同步 | `store/tax_finance/ledger_cli.py` | 180 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 貸款還款表與提早還款比較 | `store/tax_finance/loan_schedule.py` | 143 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 固定資產遷移核對工具 | `store/tax_finance/mig_fixed_assets.py` | 248 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 庫存數量與成本遷移核對 | `store/tax_finance/mig_inventory.py` | 244 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 未清 AR / AP 項目遷移核對 | `store/tax_finance/mig_open_items.py` | 291 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 期初餘額遷移核對 (GL Opening Balance) | `store/tax_finance/mig_opening_balance.py` | 246 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 香港薪資與強積金 (MPF) 供款自動核對 | `store/tax_finance/mpf_check.py` | 140 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 並行運行每日結果比較 (Parallel Run) | `store/tax_finance/parallel_run_compare.py` | 258 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 付款分拆避開審批上限偵測 | `store/tax_finance/payment_split_detect.py` | 235 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Word 薪資單 (Payslip) 批量個人化生成 | `store/tax_finance/payslip_generator.py` | 157 | docx, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 損益表同比 / 環比變動分析 (YoY / MoM) | `store/tax_finance/pl_yoy_mom.py` | 130 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 預付費用 (Prepayment) 攤銷時間表 | `store/tax_finance/prepayment_schedule.py` | 131 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Trial Balance 一鍵映射至 P&L / BS | `store/tax_finance/tb_to_financials.py` | 142 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 信貸額度測試情景資料產生器 | `store/tax_finance/uat_credit_limit_cases.py` | 113 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 付款條款到期日預期結果計算表 | `store/tax_finance/uat_due_date_expected.py` | 213 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 折扣與稅額捨入測試資料矩陣 | `store/tax_finance/uat_rounding_matrix.py` | 138 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 供應商付款習慣與集中度分析 | `store/tax_finance/vendor_payment_profile.py` | 224 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 營運資金天數 (DSO DPO DIO) 趨勢 | `store/tax_finance/working_capital_days.py` | 224 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 上市公司公告 / 財報 PDF 連結收集 | `store/web/announcement_pdf_links.py` | 107 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | JSON API 回應結構比較 | `store/web/api_json_compare.py` | 167 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開 API JSON 數據定期抓取消化 | `store/web/api_json_to_table.py` | 129 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | API UAT 個案批量執行器 | `store/web/api_uat_runner.py` | 241 | openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網站連結死鏈 (404 Broken Link) 檢查 | `store/web/broken_link_checker.py` | 138 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開銀行定期存款利率比較表 | `store/web/deposit_rate_compare.py` | 206 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 每日外幣匯率自動抓取存 Excel | `store/web/fx_rates_scraper.py` | 129 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 香港政府公告 / 稅務局新聞監察 | `store/web/gov_notice_monitor.py` | 162 | bs4, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開假期 / 交易日曆自動同步 CSV | `store/web/hk_holidays_calendar.py` | 127 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開網頁 HTML 表格一鍵轉 Excel | `store/web/html_table_to_excel.py` | 91 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁圖片批量下載與自動分類 | `store/web/image_downloader.py` | 177 | bs4, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 招聘網站會計/財務職位薪酬市場抓取 | `store/web/job_salary_scraper.py` | 210 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 登入紀錄異常測試報告 | `store/web/login_log_check.py` | 244 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 競爭對手服務/定價頁面變更通知 | `store/web/page_change_monitor.py` | 160 | requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | PDF 公開報告目錄與關鍵字快速檢索 | `store/web/pdf_report_search.py` | 193 | openpyxl, pandas, pypdf, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 電商 / 供應商商品價格變動追蹤 | `store/web/price_change_tracker.py` | 115 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 物業/租金成交價公開資料追蹤 | `store/web/public_table_tracker.py` | 210 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | RSS 新聞摘要自動收集器 | `store/web/rss_digest.py` | 150 | lxml, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | Sitemap.xml 網站全頁清單匯出 | `store/web/sitemap_export.py` | 186 | lxml, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 股票收市價與股息歷史抓取 | `store/web/stock_price_history.py` | 139 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 測試環境開工前健康檢查 | `store/web/uat_env_health.py` | 202 | openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 瀏覽器 HAR 檔慢請求與錯誤分析 | `store/web/uat_har_analyzer.py` | 127 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 應用程式日誌錯誤摘要 | `store/web/uat_log_errors.py` | 161 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 多語言畫面文字匯出檔檢查 | `store/web/ui_translation_check.py` | 216 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 多網頁 Batch 狀態碼與載入時間檢測 | `store/web/url_health_check.py` | 164 | openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁 PDF / Excel 附件批量下載器 | `store/web/web_attachment_downloader.py` | 134 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁文字轉乾淨 Markdown 存檔 | `store/web/web_to_markdown.py` | 183 | bs4, requests | ✅ 正常 |
| 📝 Word / 文件 | 審計詢證函 (Confirmation) 批量生成 | `store/word/audit_confirmations.py` | 175 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 雙語 (中/英) 合約段落並排對照表 | `store/word/bilingual_side_by_side.py` | 143 | docx | ✅ 正常 |
| 📝 Word / 文件 | 合約到期與續約通知日曆檔 | `store/word/contract_calendar.py` | 247 | openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 合同關鍵條款/日期/金額抽取 | `store/word/contract_terms_extractor.py` | 108 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 已知問題清單自動產生 | `store/word/defect_known_issues.py` | 165 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 版本說明與缺陷清單交叉核對 | `store/word/defect_release_note_check.py` | 201 | docx, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 註解 (Comments) 抽取出 Excel 追蹤表 | `store/word/docx_comments_extract.py` | 165 | lxml, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | 兩份 Word 文件文字差異比對報告 | `store/word/docx_compare_report.py` | 121 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 文件圖片批量抽取另存資料夾 | `store/word/docx_extract_images.py` | 75 | 標準庫 | ✅ 正常 |
| 📝 Word / 文件 | Word 內所有超連結抽出並驗證有效性 | `store/word/docx_link_checker.py` | 154 | lxml, openpyxl, pandas, requests | ✅ 正常 |
| 📝 Word / 文件 | Word 文件批量轉純文字 / Markdown | `store/word/docx_to_markdown.py` | 124 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 批量加上機密浮水印 / 頁尾免責聲明 | `store/word/docx_watermark_footer.py` | 107 | docx | ✅ 正常 |
| 📝 Word / 文件 | Go / No-Go 決策資料包 | `store/word/go_nogo_pack.py` | 224 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | Excel 名單批量套印 Word 信件/通知書 | `store/word/mail_merge_letters.py` | 146 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 會議紀錄 Word 自動產生 Action Items 表 | `store/word/meeting_action_items.py` | 134 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 多份 Word 文件自動合併成一本 | `store/word/merge_word_docs.py` | 81 | docx | ✅ 正常 |
| 📝 Word / 文件 | 自動產生月度工作報告 Word 封面與目錄 | `store/word/monthly_report_cover.py` | 160 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 財務摘要自動填入 Word 月結報告 | `store/word/monthly_report_filler.py` | 160 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | UAT 簽收 Word 批量填寫 | `store/word/signoff_word_fill.py` | 214 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 報表 FAQ / SOP 手冊自動由 JSON 生成 Word | `store/word/sop_from_json.py` | 167 | docx | ✅ 正常 |
| 📝 Word / 文件 | 會議紀錄抽取驗收條件清單 | `store/word/uat_acceptance_from_minutes.py` | 138 | docx, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | UAT 每日狀態報告產生器 | `store/word/uat_daily_report.py` | 239 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 截圖證據自動編成 Word 報告 | `store/word/uat_evidence_report.py` | 191 | PIL, docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | UAT 經驗總結報告初稿 | `store/word/uat_lessons_report.py` | 236 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 用戶故事轉 Given-When-Then 格式 | `store/word/uat_story_to_gwt.py` | 148 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 批量文字取代 (合約年度/公司名) | `store/word/word_batch_replace.py` | 153 | docx, openpyxl | ✅ 正常 |
| 📝 Word / 文件 | Word 文件字數、標題結構與圖片統計 | `store/word/word_doc_stats.py` | 110 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 文件樣式一致性檢查 | `store/word/word_style_check.py` | 171 | docx, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 內所有表格批量提取轉 Excel | `store/word/word_tables_to_excel.py` | 124 | docx, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 範本變數檢查器 | `store/word/word_template_vars.py` | 208 | docx, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 詞彙與公司名稱用字檢查 | `store/word/word_terms_check.py` | 224 | docx, openpyxl, pandas | ✅ 正常 |

---

## 檔案自動按月份 / 類型歸檔

- **檔案路徑**：`store/automation/auto_archive_files.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：45 行 · 1593 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將指定資料夾（預設 workspace/data_in）內嘅檔案，按「修改年月 (YYYY-MM) / 副檔名」預覽或實際搬移整理到 data_out/archived，預設啟用模擬預覽模式，安全防誤搬。

> **程式碼內註解（Docstring）**：
> 檔案自動按月份 / 副檔名歸檔
> 預設為 dry 模式（只預覽唔實際搬檔），確認無誤再改用 move 模式複製歸檔到 data_out/archived。
> 依賴：標準庫

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 複製 / 歸檔檔案

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（必須）
- 處理成個 workspace/data_in，任何檔案，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `shutil.copy2()` 複製檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `shutil`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--mode` | `dry` | - |

## 程式結構
- 函式 `def main()`（第 16 行）

## 執行方式
```powershell
python store/automation/auto_archive_files.py --mode <值>
```

---

## 自動檢查 Python 用途並產生中文 MD

- **檔案路徑**：`store/automation/auto_doc_generator.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：33 行 · 1208 bytes · 更新時間 `2026-12-20 02:52`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 AST 靜態分析 Store 內所有 Python 腳本（套件、輸入輸出、參數、函式結構與注意點），免 API 費自動產生繁體中文說明文件 store/DOCS.md 及個別 .md。

> **程式碼內註解（Docstring）**：
> 自動檢查 Store 內所有 Python 腳本用途並產生中文 Markdown 文件
> 輸出：store/DOCS.md、store/docs/*.md、workspace/data_out/STORE_DOCS.md
> 依賴：標準庫（使用 AST 靜態分析，免 API 費）

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，自動讀 store/ 入面嘅腳本

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `doc_analyzer` — 第三方功能套件
- **Python 標準庫**：`os`, `pathlib`, `sys`

## 程式結構
- 函式 `def main()`（第 17 行）

## 執行方式
```powershell
python store/automation/auto_doc_generator.py
```

---

## 設定值環境比較 (UAT 對 PROD)

- **檔案路徑**：`store/automation/config_env_compare.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：215 行 · 10744 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較兩個環境匯出設定，分開預期不同同未批准差異，並遮住含密碼字眼嘅值。

> **程式碼內註解（Docstring）**：
> 設定值環境比較 (UAT 對 PROD) (covers n300_py_102)
> 
> 比較兩個環境匯出設定，分開預期不同同未批准差異，並遮住含密碼字眼嘅值。
> 
> Input :
>     --uat        UAT 設定匯出表，欄位：Key、Value（必填）
>     --prod       PROD 設定匯出表，欄位：Key、Value（必填）
>     --approved   已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Config_Compare.xlsx，工作表：Differences、Summary；含密碼字眼嘅值會遮住
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python config_env_compare.py --uat uat.xlsx --prod prod.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--uat`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Value | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--prod`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Value | 必填 | - |

**3. 第一張工作表（名稱任意）**（參數 `--approved`，可選）
- 已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| Reason | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Key=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `fnmatch`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--uat` | `-` | UAT 設定匯出表，欄位：Key、Value（必填） |
| `--prod` | `-` | PROD 設定匯出表，欄位：Key、Value（必填） |
| `--approved` | `-` | 已批准差異表，欄位：Key，可加 Reason（Key 可以用 *） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 101 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 113 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 153 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 158 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 172 行）
- 函式 `def main()`（第 197 行）

## 執行方式
```powershell
python store/automation/config_env_compare.py --uat <值> --prod <值>
```

---

## 稅期 / 月結死線提醒清單產生器

- **檔案路徑**：`store/automation/deadline_reminder.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：119 行 · 4988 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入本年度各客戶或部門嘅年結日與報稅死線，自動列出未來 30 日內到期任務並輸出文字/CSV 清單。

> **程式碼內註解（Docstring）**：
> Tax / month-end deadline list for the next N days (covers idea_deadline_reminder).
> 
> Input : a CSV you keep (UTF-8, Excel "CSV UTF-8" is fine) with columns
>           Client, Task, Due, Repeat, Owner, Done
>         Due    = yyyy-mm-dd (or dd/mm/yyyy)
>         Repeat = blank (one-off) | monthly | quarterly | yearly
>                  repeating tasks roll forward to the next date after today
>         Done   = Y once finished for the current period (rows with Y are
>                  skipped; clear it when the next period starts)
>         A starter file with common HK items is written by --make-sample.
>         Dates in the sample are EXAMPLES - always confirm against the
>         IRD / MPFA / Companies Registry notices for your clients.
> Output: list on screen sorted by due date, plus deadlines_<today>.csv
>         Overdue items are shown first.
> 
> Example
>     python deadline_reminder.py --make-sample            (creates deadlines.csv)
>     python deadline_reminder.py --file deadlines.csv --days 30
>     python deadline_reminder.py --file deadlines.csv --today 2026-12-01
> 
> Dependencies: standard library only

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 只收 CSV；Repeat＝monthly / quarterly / yearly；可以用 --make-sample 產生範本

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Client | 必填 | - |
| Task | 必填 | - |
| Due | 必填 | - |
| Repeat | 可選 | - |
| Owner | 可選 | - |
| Done | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `calendar`, `csv`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `deadlines.csv` | - |
| `--days` | `30` | - |
| `--today` | `-` | yyyy-mm-dd (default: today) |
| `--make-sample` | `-` | - |

## 程式結構
- 函式 `def parse_date(s)`（第 41 行）
- 函式 `def add_months(d, n)`（第 51 行）
- 函式 `def next_due(due, repeat, today)`（第 58 行）
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/automation/deadline_reminder.py --file <值> --days <值>
```

---

## EML 附件批量抽取與分類

- **檔案路徑**：`store/automation/eml_extract_attachments.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：163 行 · 7377 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 EML 檔抽出附件，按月份同檔案類型另存，遇同名檔會自動加編號。

> **程式碼內註解（Docstring）**：
> EML 附件批量抽取與分類 (covers n300_py_126)
> 
> 由 EML 檔抽出附件，按月份同檔案類型另存，遇同名檔會自動加編號。
> 
> Input :
>     --folder     EML 檔資料夾（必填）
>     --types      只抽取呢啲類型，用 ; 分隔，例如 pdf;xlsx（留空全部抽取）
>     --inline     連內文圖片一齊抽取
> Output:
>     Email_Attachments 資料夾：年月 / 檔案類型，另有 Index.xlsx；危險檔案類型會略過
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python eml_extract_attachments.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- EML 電郵檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `q.write_bytes()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `email`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | EML 檔資料夾（必填） |
| `--types` | `-` | 只抽取呢啲類型，用 ; 分隔，例如 pdf;xlsx（留空全部抽取） |
| `--inline` | `-` | 連內文圖片一齊抽取 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 42 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 47 行）
- 函式 `def out_path(out, src, name)`（第 58 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 70 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 110 行）
- 函式 `def main()`（第 147 行）

## 執行方式
```powershell
python store/automation/eml_extract_attachments.py --folder <值> --types <值>
```

---

## 電郵 EML 檔批量整理成清單

- **檔案路徑**：`store/automation/eml_index.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：163 行 · 7151 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取另存嘅 EML 檔，抽取日期、寄件人、主旨同附件名，方便整理審計證據。

> **程式碼內註解（Docstring）**：
> 電郵 EML 檔批量整理成清單 (covers n300_py_125)
> 
> 讀取另存嘅 EML 檔，抽取日期、寄件人、主旨同附件名，方便整理審計證據。
> 
> Input :
>     --folder     EML 檔資料夾（必填）
>     --word       主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵）
> Output:
>     Email_Index.xlsx，有日期、寄件人、收件人、主旨、附件名同內文開頭
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python eml_index.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- EML 電郵檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `email`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | EML 檔資料夾（必填） |
| `--word` | `-` | 主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 26 行）
- 函式 `def txt(v)`（第 31 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 40 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 45 行）
- 函式 `def out_path(out, src, name)`（第 56 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 68 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 108 行）
- 函式 `def main()`（第 148 行）

## 執行方式
```powershell
python store/automation/eml_index.py --folder <值> --word <值>
```

---

## 資料夾重複檔案搜尋報告

- **檔案路徑**：`store/automation/find_duplicate_files.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：151 行 · 6462 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按大小同雜湊值搵出內容相同檔案，只列報告同可節省空間，唔會自動刪除。

> **程式碼內註解（Docstring）**：
> 資料夾重複檔案搜尋報告 (covers n300_py_121)
> 
> 按大小同雜湊值搵出內容相同檔案，只列報告同可節省空間，唔會自動刪除。
> 
> Input :
>     --folder     要搜尋嘅資料夾（必填）
>     --min-kb     細過幾多 KB 就唔理（預設 1）
> Output:
>     Duplicate_Files.xlsx，每組相同內容檔案同可節省空間；唔會刪除任何檔案
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python find_duplicate_files.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何檔案資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要搜尋嘅資料夾（必填） |
| `--min-kb` | `1` | 細過幾多 KB 就唔理 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def files(folder)`（第 33 行）
- 函式 `def out_path(out, src, name)`（第 44 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 56 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 96 行）
- 函式 `def main()`（第 136 行）

## 執行方式
```powershell
python store/automation/find_duplicate_files.py --folder <值> --min-kb <值>
```

---

## 資料夾結構前後快照比較

- **檔案路徑**：`store/automation/folder_snapshot.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：209 行 · 10031 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
記錄資料夾清單，下次執行列出新增、刪除、搬動同修改檔案。

> **程式碼內註解（Docstring）**：
> 資料夾結構前後快照比較 (covers n300_py_123)
> 
> 記錄資料夾清單，下次執行列出新增、刪除、搬動同修改檔案。
> 
> Input :
>     --folder     要記錄嘅資料夾（必填）
>     --old        上次產生嘅快照檔
>     --hash       用內容判斷有冇改動（準確但較慢）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Folder_Snapshot.xlsx，工作表：Snapshot、Changes（有 --old 先會比較）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python folder_snapshot.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何檔案資料夾

**2. Snapshot**（參數 `--old`，可選）
- 上次由呢個工具產生嘅紀錄檔

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 檔案 | 必填 | - |
| 大小 | 必填 | - |
| 修改時間 | 必填 | - |
| 雜湊值 | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 檔案=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要記錄嘅資料夾（必填） |
| `--old` | `-` | 上次產生嘅快照檔 |
| `--hash` | `-` | 用內容判斷有冇改動（準確但較慢） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/automation/folder_snapshot.py --folder <值> --old <值>
```

---

## CSV 介面檔規格驗證器

- **檔案路徑**：`store/automation/iface_csv_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：280 行 · 13564 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查編碼、分隔符、欄數、必填、日期、可選值同結尾控制列，並輸出錯誤明細。

> **程式碼內註解（Docstring）**：
> CSV 介面檔規格驗證器 (covers n300_py_080)
> 
> 檢查編碼、分隔符、欄數、必填、日期、可選值同結尾控制列，並輸出錯誤明細。
> 
> Input :
>     --file       CSV 介面檔（必填）
>     --spec       規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填）
>     --delimiter  分隔符（Tab 請填 tab）（預設 ,）
>     --encoding   預期編碼（預設 utf-8）
>     --trailer    結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額
>     --total-col  用嚟核對控制總額嘅欄名
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     CSV_Interface_Check.xlsx，工作表：Errors、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_csv_check.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- CSV 介面檔；欄名同次序要跟規格表

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| MaxLen | 可選 | - |
| Values | 可選 | - |
| Format | 可選 | - |
| Unique | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `decimal`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | CSV 介面檔（必填） |
| `--spec` | `-` | 規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填） |
| `--delimiter` | `,` | 分隔符（Tab 請填 tab） |
| `--encoding` | `utf-8` | 預期編碼 |
| `--trailer` | `-` | 結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額 |
| `--total-col` | `-` | 用嚟核對控制總額嘅欄名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 49 行）
- 函式 `def txt(v)`（第 54 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 63 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 178 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 184 行）
- 函式 `def main()`（第 259 行）

## 執行方式
```powershell
python store/automation/iface_csv_check.py --file <值> --spec <值>
```

---

## 介面重複傳送防護測試分析

- **檔案路徑**：`store/automation/iface_duplicate_post.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：245 行 · 11836 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
分析同一檔案重送後嘅目標交易，確認冇重複入帳並列出疑似重複編號。

> **程式碼內註解（Docstring）**：
> 介面重複傳送防護測試分析 (covers n300_py_085)
> 
> 分析同一檔案重送後嘅目標交易，確認冇重複入帳並列出疑似重複編號。
> 
> Input :
>     --txns       重送後目標系統交易表，欄位：Document、Reference、Amount，可加 Party、Date、Created（必填）
>     --source     來源檔，欄位：Reference、Amount（用嚟確認冇漏）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Duplicate_Post_Check.xlsx，工作表：Duplicates、Suspected、Source Check
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_duplicate_post.py --txns txns.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--txns`，必須）
- 重送後目標系統交易表，欄位：Document、Reference、Amount，可加 Party、Date、Created

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Reference | 必填 | - |
| Amount | 必填 | 金額 |
| Party | 可選 | - |
| Date | 可選 | 日期 |
| Created | 可選 | 開單日期、Created Date |

**2. 第一張工作表（名稱任意）**（參數 `--source`，可選）
- 來源檔，欄位：Reference、Amount（用嚟確認冇漏）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Reference | 必填 | - |
| Amount | 必填 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--txns` | `-` | 重送後目標系統交易表，欄位：Document、Reference、Amount，可加 Party、Date、Created（必填） |
| `--source` | `-` | 來源檔，欄位：Reference、Amount（用嚟確認冇漏） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 132 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 144 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def sums(d, cols, amount)`（第 184 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 227 行）

## 執行方式
```powershell
python store/automation/iface_duplicate_post.py --txns <值> --source <值>
```

---

## 介面檔固定長度格式驗證器

- **檔案路徑**：`store/automation/iface_fixed_width.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：270 行 · 12457 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按欄位起點、長度同類型規格檢查固定長度文字檔，列出列號、欄位同錯誤原因。

> **程式碼內註解（Docstring）**：
> 介面檔固定長度格式驗證器 (covers n300_py_079)
> 
> 按欄位起點、長度同類型規格檢查固定長度文字檔，列出列號、欄位同錯誤原因。
> 
> Input :
>     --file       固定長度文字檔（必填）
>     --spec       規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填）
>     --length     每列總長度（留空就用規格最尾位置）
>     --prefix     只檢查以呢啲字開頭嘅列，例如 D
>     --encoding   檔案編碼，例如 utf-8、big5、cp950（預設 utf-8）
>     --bytes      按 byte 計位置（主機或銀行檔常用）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Fixed_Width_Check.xlsx，工作表：Errors、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_fixed_width.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- 固定長度文字檔；欄位位置由規格表決定

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Start | 必填 | - |
| Length | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| Format | 可選 | - |
| Values | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 固定長度文字檔（必填） |
| `--spec` | `-` | 規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填） |
| `--length` | `-` | 每列總長度（留空就用規格最尾位置） |
| `--prefix` | `-` | 只檢查以呢啲字開頭嘅列，例如 D |
| `--encoding` | `utf-8` | 檔案編碼，例如 utf-8、big5、cp950 |
| `--bytes` | `-` | 按 byte 計位置（主機或銀行檔常用） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 119 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 124 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 136 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 176 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 182 行）
- 函式 `def main()`（第 249 行）

## 執行方式
```powershell
python store/automation/iface_fixed_width.py --file <值> --spec <值>
```

---

## 介面傳送與接收數量核對

- **檔案路徑**：`store/automation/iface_send_receive.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：223 行 · 11294 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將來源傳送紀錄同目標接收紀錄按訊息編號配對，列出遺失、重複同延遲訊息。

> **程式碼內註解（Docstring）**：
> 介面傳送與接收數量核對 (covers n300_py_084)
> 
> 將來源傳送紀錄同目標接收紀錄按訊息編號配對，列出遺失、重複同延遲訊息。
> 
> Input :
>     --sent       來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填）
>     --received   目標接收紀錄，欄位：Message ID、Time，可加 Status（必填）
>     --max-minutes 超過幾多分鐘當作延遲（預設 15）
>     --errors     視為失敗嘅接收狀態（預設 Error;Failed;Rejected;失敗）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Interface_Match.xlsx，工作表：Issues、All、By Type
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_send_receive.py --sent sent --received received
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--sent`，必須）
- 來源傳送紀錄，欄位：Message ID、Time，可加 Type

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Message ID | 必填 | - |
| Time | 必填 | - |
| Type | 可選 | 類型 |

**2. 第一張工作表（名稱任意）**（參數 `--received`，必須）
- 目標接收紀錄，欄位：Message ID、Time，可加 Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Message ID | 必填 | - |
| Time | 必填 | - |
| Status | 可選 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Message ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--sent` | `-` | 來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填） |
| `--received` | `-` | 目標接收紀錄，欄位：Message ID、Time，可加 Status（必填） |
| `--max-minutes` | `15` | 超過幾多分鐘當作延遲 |
| `--errors` | `Error;Failed;Rejected;失敗` | 視為失敗嘅接收狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/automation/iface_send_receive.py --sent <值> --received <值>
```

---

## XML 介面檔 XSD 驗證與摘要

- **檔案路徑**：`store/automation/iface_xml_xsd.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：160 行 · 6879 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 XSD 規格批量驗證 XML 檔，列出錯誤行號同重要交易欄位摘要。

> **程式碼內註解（Docstring）**：
> XML 介面檔 XSD 驗證與摘要 (covers n300_py_081)
> 
> 用 XSD 規格批量驗證 XML 檔，列出錯誤行號同重要交易欄位摘要。
> 
> Input :
>     --folder     XML 檔案資料夾（必填）
>     --xsd        XSD 規格檔（必填）
>     --fields     要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount
> Output:
>     XML_Check.xlsx，工作表：Files、Errors、Fields
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_xml_xsd.py --folder folder --xsd xsd.xlsx
> 
> Dependencies: pandas, openpyxl, lxml

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- XML 檔資料夾

**2. 唔係工作表**（參數 `--xsd`，必須）
- XSD 規格檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | XML 檔案資料夾（必填） |
| `--xsd` | `-` | XSD 規格檔（必填） |
| `--fields` | `-` | 要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 42 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 47 行）
- 函式 `def out_path(out, src, name)`（第 58 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 70 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 110 行）
- 函式 `def main()`（第 144 行）

## 執行方式
```powershell
python store/automation/iface_xml_xsd.py --folder <值> --xsd <值>
```

---

## 長路徑與非法檔名檢查

- **檔案路徑**：`store/automation/path_name_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：128 行 · 6677 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料夾，列出路徑過長、保留字、尾端空格同搬去 SharePoint 可能失敗嘅檔名。

> **程式碼內註解（Docstring）**：
> 長路徑與非法檔名檢查 (covers n300_py_122)
> 
> 掃描資料夾，列出路徑過長、保留字、尾端空格同搬去 SharePoint 可能失敗嘅檔名。
> 
> Input :
>     --folder     要檢查嘅資料夾（必填）
>     --target     將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度）
>     --max        SharePoint 路徑長度上限（預設 400）
> Output:
>     Path_Check.xlsx，列出過長、保留字、特殊字元、尾端空格同大小寫重複；唔會改名
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python path_name_check.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何檔案資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要檢查嘅資料夾（必填） |
| `--target` | `-` | 將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度） |
| `--max` | `400` | SharePoint 路徑長度上限 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 112 行）

## 執行方式
```powershell
python store/automation/path_name_check.py --folder <值> --target <值>
```

---

## QR Code 批量產生標籤檔

- **檔案路徑**：`store/automation/qr_label_sheet.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：310 行 · 13099 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由資產或文件編號批量產生 QR Code，並排入可列印 Excel 標籤表。

> **程式碼內註解（Docstring）**：
> QR Code 批量產生標籤檔 (covers n300_py_138)
> 
> 由資產或文件編號批量產生 QR Code，並排入可列印 Excel 標籤表。
> 
> Input :
>     --data       清單，欄位：Code，可加 Label（必填）
>     --cols       每行幾多個標籤（預設 3）
>     --size       QR Code 大細（像素）（預設 110）
>     --prefix     加喺編號前面嘅文字，例如 https://example.com/asset/
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     QR_Labels.xlsx，A4 可列印標籤表；唔使安裝額外套件，每個內容最多約 210 個英文字
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python qr_label_sheet.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl, Pillow

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 清單，欄位：Code，可加 Label

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Code | 必填 | - |
| Label | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Code=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 清單，欄位：Code，可加 Label（必填） |
| `--cols` | `3` | 每行幾多個標籤 |
| `--size` | `110` | QR Code 大細（像素） |
| `--prefix` | `-` | 加喺編號前面嘅文字，例如 https://example.com/asset/ |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def gf_mul(x, y)`（第 122 行）
- 函式 `def ecc_bytes(data, n)`（第 130 行） — Reed-Solomon 糾錯碼。
- 函式 `def raw_bits(v)`（第 144 行）
- 函式 `def qr_matrix(text)`（第 152 行） — 文字轉 QR Code 黑白格（True 係黑），UTF-8 byte mode。
- 函式 `def run(a)`（第 251 行）
- 函式 `def main()`（第 291 行）

## 執行方式
```powershell
python store/automation/qr_label_sheet.py --data <值> --cols <值>
```

---

## 報表產生時間基準比較

- **檔案路徑**：`store/automation/report_timing.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：238 行 · 11136 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
匯入各輪報表執行秒數，比較平均、最慢同目標時間，標示變慢項目。

> **程式碼內註解（Docstring）**：
> 報表產生時間基準比較 (covers n300_py_090)
> 
> 匯入各輪報表執行秒數，比較平均、最慢同目標時間，標示變慢項目。
> 
> Input :
>     --log        執行時間表，欄位：Report、Round、Seconds（必填）
>     --targets    目標表，欄位：Report、Target（秒）
>     --slower     比上一輪慢幾多百分比先標示（預設 20）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Report_Timing.xlsx，工作表：Compare、Averages、Details
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_timing.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 執行時間表，欄位：Report、Round、Seconds

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Report | 必填 | - |
| Round | 必填 | 輪次、Cycle |
| Seconds | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--targets`，可選）
- 目標表，欄位：Report、Target（秒）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Report | 必填 | - |
| Target | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Report=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 執行時間表，欄位：Report、Round、Seconds（必填） |
| `--targets` | `-` | 目標表，欄位：Report、Target（秒） |
| `--slower` | `20` | 比上一輪慢幾多百分比先標示 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 171 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 177 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 182 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 196 行）
- 函式 `def main()`（第 220 行）

## 執行方式
```powershell
python store/automation/report_timing.py --log <值> --targets <值>
```

---

## 測試資料敏感內容掃描

- **檔案路徑**：`store/automation/sensitive_scan.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：181 行 · 8871 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描測試檔入面似電話、電郵、身份證或者戶口號碼嘅內容，只輸出位置同遮蓋值。

> **程式碼內註解（Docstring）**：
> 測試資料敏感內容掃描 (covers n300_py_101)
> 
> 掃描測試檔入面似電話、電郵、身份證或者戶口號碼嘅內容，只輸出位置同遮蓋值。
> 
> Input :
>     --folder     要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填）
>     --allow      視為測試用嘅電郵網域（預設 example.com;example.org;test.com）
> Output:
>     Sensitive_Scan.xlsx，只列位置同遮蓋後嘅值，唔會寫出原文
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python sensitive_scan.py --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何資料夾；Excel 會掃描全部工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填） |
| `--allow` | `example.com;example.org;test.com` | 視為測試用嘅電郵網域 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def txt(v)`（第 35 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 44 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 49 行）
- 函式 `def out_path(out, src, name)`（第 60 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 72 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 112 行）
- 函式 `def main()`（第 166 行）

## 執行方式
```powershell
python store/automation/sensitive_scan.py --folder <值> --allow <值>
```

---

## 簽收文件齊備檢查

- **檔案路徑**：`store/automation/signoff_docs_check.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：235 行 · 11646 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按模組檢查簽收檔、版本、日期同簽署人欄位，列出仍欠文件嘅部門。

> **程式碼內註解（Docstring）**：
> 簽收文件齊備檢查 (covers n300_py_111)
> 
> 按模組檢查簽收檔、版本、日期同簽署人欄位，列出仍欠文件嘅部門。
> 
> Input :
>     --modules    模組表，欄位：Module，可加 Department、Version（預期版本）（必填）
>     --folder     簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填）
>     --signer     簽署人欄位名稱（預設 簽署人;簽名;Signed-by;Signature）
>     --date       日期欄位名稱（預設 日期;Date）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Signoff_Check.xlsx，列出欠文件、版本唔啱同未簽部分；掃描 PDF 只能檢查檔名
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python signoff_docs_check.py --modules modules.xlsx --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx, pypdf

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--modules`，必須）
- 模組表，欄位：Module，可加 Department、Version（預期版本）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Department | 可選 | 部門 |
| Version | 可選 | 版本 |

**2. 唔係工作表**（參數 `--folder`，必須）
- 簽收文件資料夾（docx / pdf），檔名要包括模組名稱

**唔同名點算**：欄名唔同：填 --map，例如 Module=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--modules` | `-` | 模組表，欄位：Module，可加 Department、Version（預期版本）（必填） |
| `--folder` | `-` | 簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填） |
| `--signer` | `簽署人;簽名;Signed-by;Signature` | 簽署人欄位名稱 |
| `--date` | `日期;Date` | 日期欄位名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 107 行）
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 216 行）

## 執行方式
```powershell
python store/automation/signoff_docs_check.py --modules <值> --folder <值>
```

---

## UAT 文件版本齊全與命名檢查

- **檔案路徑**：`store/automation/uat_doc_naming.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：220 行 · 10963 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按命名規則檢查計劃、個案、報告同簽收檔，列出錯名、舊版本同缺少文件。

> **程式碼內註解（Docstring）**：
> UAT 文件版本齊全與命名檢查 (covers n300_py_120)
> 
> 按命名規則檢查計劃、個案、報告同簽收檔，列出錯名、舊版本同缺少文件。
> 
> Input :
>     --folder     UAT 文件資料夾（必填）
>     --pattern    命名規則，可用 {type}、{module}、{version}、{date}（預設 {type}_{module}_v{version}）
>     --required   必備文件表，欄位：Type、Module
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Doc_Check.xlsx，工作表：Files（錯名同舊版本）、Missing；唔會改名或刪除
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_doc_naming.py --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- UAT 文件資料夾

**2. 第一張工作表（名稱任意）**（參數 `--required`，可選）
- 必備文件表，欄位：Type、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Type | 必填 | 類型 |
| Module | 必填 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Type=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | UAT 文件資料夾（必填） |
| `--pattern` | `{type}_{module}_v{version}` | 命名規則，可用 {type}、{module}、{version}、{date} |
| `--required` | `-` | 必備文件表，欄位：Type、Module |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 202 行）

## 執行方式
```powershell
python store/automation/uat_doc_naming.py --folder <值> --pattern <值>
```

---

## 按測試編號自動建立證據資料夾

- **檔案路徑**：`store/automation/uat_evidence_folders.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：134 行 · 6003 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取個案表，為每個模組、個案同輪次建立資料夾，並放入空白證據說明檔。

> **程式碼內註解（Docstring）**：
> 按測試編號自動建立證據資料夾 (covers n300_py_031)
> 
> 讀取個案表，為每個模組、個案同輪次建立資料夾，並放入空白證據說明檔。
> 
> Input :
>     --cases      個案表，欄位：Case ID，可加 Module、Title（必填）
>     --round      輪次（預設 R1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence 資料夾：輪次 / 模組 / 個案編號，每個有一份證據說明.txt；重複執行只會補建
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_folders.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID，可加 Module、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `note.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID，可加 Module、Title（必填） |
| `--round` | `R1` | 輪次 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def run(a)`（第 98 行）
- 函式 `def main()`（第 117 行）

## 執行方式
```powershell
python store/automation/uat_evidence_folders.py --cases <值> --round <值>
```

---

## 證據缺漏檢查報告

- **檔案路徑**：`store/automation/uat_evidence_gaps.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：217 行 · 10383 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對已通過個案同證據資料夾，列出冇證據、空檔案或者證據日期早過執行日期嘅個案。

> **程式碼內註解（Docstring）**：
> 證據缺漏檢查報告 (covers n300_py_034)
> 
> 比對已通過個案同證據資料夾，列出冇證據、空檔案或者證據日期早過執行日期嘅個案。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Result，可加 Date（執行日期）、Tester（必填）
>     --folder     證據資料夾，每個個案一個子資料夾（必填）
>     --done       要有證據嘅結果（預設 Pass;Passed;Fail;Failed;通過;失敗）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence_Gaps.xlsx，列出冇證據、空檔案、早過執行日期同唔認識嘅資料夾
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_gaps.py --cases cases.xlsx --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Result，可加 Date（執行日期）、Tester

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 可選 | 日期 |
| Tester | 可選 | 測試員、Tested By |

**2. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾，每個個案一個子資料夾，名稱＝Case ID

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Result，可加 Date（執行日期）、Tester（必填） |
| `--folder` | `-` | 證據資料夾，每個個案一個子資料夾（必填） |
| `--done` | `Pass;Passed;Fail;Failed;通過;失敗` | 要有證據嘅結果 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 100 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 113 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 199 行）

## 執行方式
```powershell
python store/automation/uat_evidence_gaps.py --cases <值> --folder <值>
```

---

## 證據檔案雜湊值清單（防改動）

- **檔案路徑**：`store/automation/uat_evidence_hash.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：208 行 · 9719 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
為所有證據檔計算 SHA-256、大小同時間，下次執行可列出被改、被刪同新增檔案。

> **程式碼內註解（Docstring）**：
> 證據檔案雜湊值清單（防改動） (covers n300_py_035)
> 
> 為所有證據檔計算 SHA-256、大小同時間，下次執行可列出被改、被刪同新增檔案。
> 
> Input :
>     --folder     證據資料夾（必填）
>     --old        上次產生嘅清單檔，用嚟比較
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence_Hash.xlsx，工作表：Files、Changes（有 --old 先會比較）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_hash.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾

**2. Files**（參數 `--old`，可選）
- 上次由呢個工具產生嘅清單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 檔案 | 必填 | - |
| SHA-256 | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 檔案=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾（必填） |
| `--old` | `-` | 上次產生嘅清單檔，用嚟比較 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def files(folder)`（第 104 行）
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/automation/uat_evidence_hash.py --folder <值> --old <值>
```

---

## 證據包按模組壓縮與目錄產生

- **檔案路徑**：`store/automation/uat_evidence_zip.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：145 行 · 6158 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將證據按模組及輪次壓縮，附目錄清單同檔案數，超出指定大小自動分包。

> **程式碼內註解（Docstring）**：
> 證據包按模組壓縮與目錄產生 (covers n300_py_045)
> 
> 將證據按模組及輪次壓縮，附目錄清單同檔案數，超出指定大小自動分包。
> 
> Input :
>     --folder     證據資料夾，第一層子資料夾當作模組（必填）
>     --max-mb     每個 ZIP 最多幾多 MB（以原檔大小計）（預設 20）
>     --round      輪次（預設 R1）
> Output:
>     UAT_Evidence_Zip 資料夾，每個模組一個或多個 ZIP，另有 Index.xlsx
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_zip.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾，第一層子資料夾＝模組

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾，第一層子資料夾當作模組（必填） |
| `--max-mb` | `20` | 每個 ZIP 最多幾多 MB（以原檔大小計） |
| `--round` | `R1` | 輪次 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def files(folder)`（第 33 行）
- 函式 `def out_path(out, src, name)`（第 44 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 56 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 96 行）
- 函式 `def main()`（第 129 行）

## 執行方式
```powershell
python store/automation/uat_evidence_zip.py --folder <值> --max-mb <值>
```

---

## 修改前後畫面截圖差異標示

- **檔案路徑**：`store/automation/uat_image_diff.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：106 行 · 4056 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較同一畫面兩張截圖，圈出有改動位置並計算差異比例，可忽略指定時間區域。

> **程式碼內註解（Docstring）**：
> 修改前後畫面截圖差異標示 (covers n300_py_037)
> 
> 比較同一畫面兩張截圖，圈出有改動位置並計算差異比例，可忽略指定時間區域。
> 
> Input :
>     --before     修改前截圖檔（必填）
>     --after      修改後截圖檔（必填）
>     --ignore     忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置
>     --tolerance  顏色差幾多先當有改動（0 至 255）（預設 20）
> Output:
>     UAT_Image_Diff.png，左邊係舊圖，右邊係新圖並圈出改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_image_diff.py --before before.xlsx --after after.xlsx
> 
> Dependencies: openpyxl, Pillow, numpy

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--before`，必須）
- 修改前截圖

**2. 唔係工作表**（參數 `--after`，必須）
- 修改後截圖

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `numpy` — 數值運算與陣列計算
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--before` | `-` | 修改前截圖檔（必填） |
| `--after` | `-` | 修改後截圖檔（必填） |
| `--ignore` | `-` | 忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置 |
| `--tolerance` | `20` | 顏色差幾多先當有改動（0 至 255） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 45 行）
- 函式 `def main()`（第 89 行）

## 執行方式
```powershell
python store/automation/uat_image_diff.py --before <值> --after <值>
```

---

## 截圖敏感區域批量遮蓋

- **檔案路徑**：`store/automation/uat_redact_screenshots.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：197 行 · 8617 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定座標為截圖加實色遮罩，保留原檔並輸出遮蓋版本，方便交俾外部供應商。

> **程式碼內註解（Docstring）**：
> 截圖敏感區域批量遮蓋 (covers n300_py_036)
> 
> 按設定座標為截圖加實色遮罩，保留原檔並輸出遮蓋版本，方便交俾外部供應商。
> 
> Input :
>     --folder     截圖資料夾（必填）
>     --boxes      遮蓋區域表，欄位：Left、Top、Width、Height，可加 File（留空代表全部圖片，可用 *）（必填）
>     --color      遮蓋顏色（預設 black）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Redacted 資料夾，輸出全新 PNG，唔保留原圖拍攝資料；原圖冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_redact_screenshots.py --folder folder --boxes boxes.xlsx
> 
> Dependencies: pandas, openpyxl, Pillow

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 截圖資料夾

**2. 第一張工作表（名稱任意）**（參數 `--boxes`，必須）
- 遮蓋區域表，欄位：Left、Top、Width、Height，可加 File（留空代表全部圖片，可用 *）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Left | 必填 | - |
| Top | 必填 | - |
| Width | 必填 | - |
| Height | 必填 | - |
| File | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Left=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `fnmatch`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 截圖資料夾（必填） |
| `--boxes` | `-` | 遮蓋區域表，欄位：Left、Top、Width、Height，可加 File（留空代表全部圖片，可用 *）（必填） |
| `--color` | `black` | 遮蓋顏色 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 99 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def files(folder)`（第 114 行）
- 函式 `def out_path(out, src, name)`（第 125 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 137 行）
- 函式 `def main()`（第 179 行）

## 執行方式
```powershell
python store/automation/uat_redact_screenshots.py --folder <值> --boxes <值>
```

---

## 截圖檔按個案步驟自動改名

- **檔案路徑**：`store/automation/uat_rename_screenshots.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：236 行 · 11384 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按拍攝時間將截圖對應到執行紀錄，改名為個案、步驟同時間格式，改名前先預覽。

> **程式碼內註解（Docstring）**：
> 截圖檔按個案步驟自動改名 (covers n300_py_032)
> 
> 按拍攝時間將截圖對應到執行紀錄，改名為個案、步驟同時間格式，改名前先預覽。
> 
> Input :
>     --folder     截圖資料夾（必填）
>     --log        執行紀錄表，欄位：Case ID、Start，可加 End、Step（必填）
>     --gap        冇填 End 時，最多當幾多分鐘內屬於該個案（預設 10）
>     --apply      真正改名（唔填就只預覽）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Screenshot_Plan.xlsx；加 --apply 先會改名，未配對嘅圖片唔會郁
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rename_screenshots.py --folder folder --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 截圖資料夾

**2. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 執行紀錄表，欄位：Case ID、Start，可加 End、Step

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Start | 必填 | - |
| End | 可選 | - |
| Step | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 截圖資料夾（必填） |
| `--log` | `-` | 執行紀錄表，欄位：Case ID、Start，可加 End、Step（必填） |
| `--gap` | `10` | 冇填 End 時，最多當幾多分鐘內屬於該個案 |
| `--apply` | `-` | 真正改名（唔填就只預覽） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 102 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def files(folder)`（第 115 行）
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 178 行）
- 函式 `def main()`（第 217 行）

## 執行方式
```powershell
python store/automation/uat_rename_screenshots.py --folder <值> --log <值>
```

---

## 測試資料重設包產生器

- **檔案路徑**：`store/automation/uat_reset_pack.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：193 行 · 8430 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每輪開始前要用嘅匯入檔、列數、控制總數同檔案雜湊值打包，確保每輪用同一批資料。

> **程式碼內註解（Docstring）**：
> 測試資料重設包產生器 (covers n300_py_030)
> 
> 將每輪開始前要用嘅匯入檔、列數、控制總數同檔案雜湊值打包，確保每輪用同一批資料。
> 
> Input :
>     --folder     放晒匯入檔嘅資料夾（必填）
>     --name       今輪名稱（預設 Round1）
>     --amount-col 要計控制總數嘅欄名（預設 Amount）
>     --check      之前產生嘅 ZIP，用嚟核對資料夾有冇改過
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Reset_名稱.zip，入面有全部檔案同 manifest.json；用 --check 就只核對
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_reset_pack.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 匯入檔資料夾；冇呢個金額欄嘅檔案只計列數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Amount | 可選 | `--amount-col` |

**2. 唔係工作表**（參數 `--check`，可選）
- 之前由呢個工具產生嘅 ZIP

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `json`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 放晒匯入檔嘅資料夾（必填） |
| `--name` | `Round1` | 今輪名稱 |
| `--amount-col` | `Amount` | 要計控制總數嘅欄名 |
| `--check` | `-` | 之前產生嘅 ZIP，用嚟核對資料夾有冇改過 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def files(folder)`（第 119 行）
- 函式 `def out_path(out, src, name)`（第 130 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 142 行）
- 函式 `def main()`（第 174 行）

## 執行方式
```powershell
python store/automation/uat_reset_pack.py --folder <值> --name <值>
```

---

## ZIP 檔內容清單與批量搜尋

- **檔案路徑**：`store/automation/zip_content_search.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：175 行 · 7601 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
唔解壓就列出多個 ZIP 入面嘅檔名、大小同日期，並可按關鍵字搜尋。

> **程式碼內註解（Docstring）**：
> ZIP 檔內容清單與批量搜尋 (covers n300_py_124)
> 
> 唔解壓就列出多個 ZIP 入面嘅檔名、大小同日期，並可按關鍵字搜尋。
> 
> Input :
>     --folder     ZIP 檔資料夾（必填）
>     --word       檔名關鍵字，多個用 ; 分隔，可以用 *
>     --content    內容關鍵字（只搜尋文字檔，例如 csv、txt、xml）
> Output:
>     ZIP_Contents.xlsx，唔會解壓到硬碟
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python zip_content_search.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- ZIP 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `fnmatch`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | ZIP 檔資料夾（必填） |
| `--word` | `-` | 檔名關鍵字，多個用 ; 分隔，可以用 * |
| `--content` | `-` | 內容關鍵字（只搜尋文字檔，例如 csv、txt、xml） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 42 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 47 行）
- 函式 `def out_path(out, src, name)`（第 58 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 70 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 110 行）
- 函式 `def main()`（第 159 行）

## 執行方式
```powershell
python store/automation/zip_content_search.py --folder <值> --word <值>
```

---

## 審計紀錄欄位完整度檢查

- **檔案路徑**：`store/database/audit_trail_check.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：220 行 · 10984 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查改動紀錄是否有用戶、時間、舊值、新值同單據編號，並列出漏記交易。

> **程式碼內註解（Docstring）**：
> 審計紀錄欄位完整度檢查 (covers n300_py_098)
> 
> 檢查改動紀錄是否有用戶、時間、舊值、新值同單據編號，並列出漏記交易。
> 
> Input :
>     --audit      審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action（必填）
>     --txns       改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記）
>     --generic    唔應該出現嘅共用帳戶（預設 system;admin;sa;root;batch）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Audit_Trail_Check.xlsx，工作表：Issues、Missing Log、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python audit_trail_check.py --audit audit.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--audit`，必須）
- 審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Document | 必填 | - |
| Old | 必填 | - |
| New | 必填 | - |
| Field | 可選 | - |
| Action | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--txns`，可選）
- 改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| User | 可選 | 用戶、使用者 |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--audit` | `-` | 審計紀錄表，欄位：User、Time、Document、Old、New，可加 Field、Action（必填） |
| `--txns` | `-` | 改動過嘅交易表，欄位：Document，可加 User（用嚟搵漏記） |
| `--generic` | `system;admin;sa;root;batch` | 唔應該出現嘅共用帳戶 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 202 行）

## 執行方式
```powershell
python store/database/audit_trail_check.py --audit <值> --txns <值>
```

---

## 大型 CSV 分批轉入 SQLite 防爆記憶體

- **檔案路徑**：`store/database/big_csv_to_sqlite.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：80 行 · 3516 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
使用 chunksize 逐批寫入百萬行級 CSV 並建立索引。

> **程式碼內註解（Docstring）**：
> Load a very large CSV (millions of rows) into SQLite in chunks, then index it (covers py_db_08).
> 
> Only --chunksize rows are in memory at a time, so a 5 GB GL dump loads on
> an ordinary laptop. Steps:
>   1. reads the CSV in chunks (pandas chunksize); all columns as text by
>      default so codes keep their leading zeros (--numeric "Amount,Qty"
>      converts the named columns to numbers; commas are removed first)
>   2. appends each chunk to the table inside one transaction, with
>      PRAGMA journal_mode=WAL / synchronous=OFF for speed during the load
>   3. creates indexes on --index columns (e.g. "Account,Date")
>   4. ANALYZE + prints rows / seconds and checks the row count
> --replace drops the table first; otherwise rows are appended.
> Encoding: utf-8-sig by default; use --encoding big5 or cp950 for old HK
> system exports, or gb18030 for mainland ones.
> 
> Example
>     python big_csv_to_sqlite.py --csv gl_2020_2026.csv --db gl.db --table gl --numeric Amount --index "Account,Date" --replace
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--csv`，必須）
- 大型 CSV，第 1 列係標題，欄位不限；欄名會變成資料庫欄名

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--csv` | `-` | - |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--chunksize` | `100000` | - |
| `--numeric` | `-` | columns to store as numbers |
| `--index` | `-` | columns to index, comma separated |
| `--sep` | `,` | - |
| `--encoding` | `utf-8-sig` | - |
| `--replace` | `-` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/database/big_csv_to_sqlite.py --csv <值> --db <值>
```

---

## CSV 欄位型態與空值品質稽核

- **檔案路徑**：`store/database/data_quality_audit.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：111 行 · 5224 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查資料庫欄位嘅 NULL 比例、唯一值數與異常極值。

> **程式碼內註解（Docstring）**：
> Column-by-column data quality audit of a CSV / Excel file or SQLite table (covers py_db_05).
> 
> For each column:
>   * inferred type (number / date / text / mixed), % numbers, % dates
>   * NULL / blank count and %, distinct values, duplicate values
>   * min, max, mean, median for numbers; earliest / latest for dates
>   * outliers: values outside Q1 - 3*IQR .. Q3 + 3*IQR (count + examples)
>   * values with leading / trailing spaces, text numbers in a number column
>   * top 5 most frequent values
> Flags (column "Check"): HIGH NULLS (>= --null-pct), MIXED TYPES, OUTLIERS,
> SPACES, ALL SAME VALUE, POSSIBLE KEY (all distinct).
> Output: Data_Quality.xlsx with "Columns" (one row per column) and
>         "Outliers" (rows that hit the outlier rule, with row number).
> 
> Example
>     python data_quality_audit.py --input vendor_master.csv
>     python data_quality_audit.py --db finance.db --table gl --null-pct 20
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，同其他來源揀一樣）
- 任何表格，欄位不限

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `res.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--null-pct` | `10.0` | - |
| `--out` | `Data_Quality.xlsx` | - |

## 程式結構
- 函式 `def main()`（第 29 行）

## 執行方式
```powershell
python store/database/data_quality_audit.py --input <值> --sheet <值>
```

---

## ERP 匯出檔差異同步 (Upsert)

- **檔案路徑**：`store/database/erp_upsert_sync.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：145 行 · 6806 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊 CSV，自動新增/更新變動紀錄並保留 Audit Log。

> **程式碼內註解（Docstring）**：
> Sync a new ERP export into SQLite: insert new rows, update changed ones, keep an audit log (covers py_db_06).
> 
> Each run compares the new CSV/Excel export with the table in the database,
> matched by a key (one or more columns, e.g. --key "Vendor Code"):
>   * NEW key      -> inserted
>   * changed row  -> updated; every changed field is written to audit_log
>                     (table, key, column, old value, new value, time, file)
>   * same row     -> left alone
>   * key missing from the new file -> reported; with --mark-deleted the row
>                     gets _deleted = 1 (never physically deleted)
> All work is one transaction: if anything fails nothing is changed.
> Use --dry-run to see the counts without writing.
> 
> Example
>     python erp_upsert_sync.py --db master.db --table vendors --key "Vendor Code" --input vendor_export_20261219.csv
>     python erp_upsert_sync.py --db master.db --table customers --key "Entity,Customer No" --input cust.xlsx --mark-deleted
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- ERP 匯出檔；其他欄名要同資料表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 必填 | `--key` |

**2. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫；資料表用 --table 指定

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--key` | `-` | key column(s), comma separated (header names in the file) |
| `--input` | `-` | - |
| `--mark-deleted` | `-` | - |
| `--dry-run` | `-` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/database/erp_upsert_sync.py --db <值> --table <值>
```

---

## 多份 Excel 批量匯入 SQLite 資料庫

- **檔案路徑**：`store/database/excel_to_sqlite.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：105 行 · 4237 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 `data_in` 所有 Excel/CSV 建立資料表存入本地 `.db`。

> **程式碼內註解（Docstring）**：
> Load every Excel / CSV file in a folder into a local SQLite database (covers py_db_01).
> 
> Each sheet becomes one table:
>     table name = <file name>[_<sheet name>]  (lower case, non-letters -> _)
>     or all files into ONE table with --table NAME (columns lined up by name)
> Columns names are cleaned the same way; a column _source_file (and
> _source_sheet) is added so every row can be traced back.
> --if-exists replace (default) | append | fail
> CSV files are read in chunks, so big CSVs do not run out of memory.
> A table _load_log records file, sheet, table, rows and time of each load.
> 
> Example
>     python excel_to_sqlite.py --folder data_in --db finance.db
>     python excel_to_sqlite.py --folder monthly_gl --db gl.db --table gl --if-exists append
> 
> Then query with:  sqlite3 finance.db   or   sqlite_query_to_excel.py
> 
> Dependencies: sqlite3 (standard library), pandas (openpyxl for .xlsx)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Excel / CSV 資料夾；每張工作表會變成一個資料表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `data_in` | - |
| `--db` | `data.db` | - |
| `--table` | `-` | load everything into this one table |
| `--if-exists` | `replace` | - |
| `--chunksize` | `50000` | - |

## 程式結構
- 函式 `def clean(name)`（第 30 行）
- 函式 `def unique_cols(cols)`（第 37 行）
- 函式 `def write(con, df, table, if_exists, src_file, src_sheet)`（第 47 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/database/excel_to_sqlite.py --folder <值> --db <值>
```

---

## 自動產生假測試數據填入 SQLite

- **檔案路徑**：`store/database/fake_test_data.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：133 行 · 7420 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
建立匿名化假發票/客戶資料，方便放心測試同俾 AI 改碼。

> **程式碼內註解（Docstring）**：
> 自動產生假測試數據填入 SQLite (covers py2_db_03)
> 
> Makes a database of made-up customers, suppliers, invoices, invoice lines and
> payments, so you can test scripts or show a database to an AI tool without real
> client data. Every name, phone, address and number is invented; nothing is
> taken from real records. The same --seed always gives the same data.
> 
> Input : options only
>           --db        output file (default fake_accounts.db; must not exist
>                       unless you add --overwrite)
>           --customers --suppliers --invoices  how many of each
>           --start / --end  invoice date range
>           --seed      random seed (default 42)
> Output: SQLite file with tables customers, suppliers, invoices, invoice_lines,
>         payments (with foreign keys), and a view v_ar_open (unpaid balance per
>         invoice). Some invoices are part-paid or unpaid on purpose, a few
>         payments are late, and about 1% of invoices are exact duplicates, so
>         checks like aging and duplicate detection have something to find.
> 
> Example
>     python fake_test_data.py
>     python fake_test_data.py --db demo.db --customers 200 --invoices 5000 --seed 7 --overwrite
> 
> Dependencies: none (sqlite3, random are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `random`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `fake_accounts.db` | - |
| `--customers` | `50` | - |
| `--suppliers` | `20` | - |
| `--invoices` | `500` | - |
| `--start` | `2026-01-01` | - |
| `--end` | `2026-12-31` | - |
| `--seed` | `42` | - |
| `--overwrite` | `-` | - |

## 程式結構
- 函式 `def company(rng)`（第 43 行）
- 函式 `def phone(rng)`（第 47 行）
- 函式 `def main()`（第 51 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`p.unlink`），請小心使用。

## 執行方式
```powershell
python store/database/fake_test_data.py --db <值> --customers <值>
```

---

## Excel 欄位對照規則匯入 DB 自動清洗

- **檔案路徑**：`store/database/mapping_rules_import.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：146 行 · 7043 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按 JSON 對應表將唔同格式 CSV 統一寫入同一主表。

> **程式碼內註解（Docstring）**：
> Excel 欄位對照規則匯入 DB 自動清洗 (covers py2_db_10)
> 
> Loads CSV / Excel files that come in different layouts (e.g. statements from
> different banks) into ONE table, using a JSON mapping file you keep.
> 
> Input : --rules mapping JSON, for example
>           {
>             "table": "bank_txn",
>             "key": ["account", "txn_date", "amount", "description"],
>             "columns": {"txn_date": "date", "description": "text", "amount": "money",
>                         "account": "text", "source": "text"},
>             "sources": [
>               {"match": "hsbc_*.csv", "map": {"Date": "txn_date", "Transaction Details": "description",
>                                              "Amount": "amount"},
>                "date_format": "%d/%m/%Y", "constants": {"account": "HSBC 001", "source": "HSBC"}},
>               {"match": "boc_*.xlsx", "map": {"交易日期": "txn_date", "摘要": "description",
>                                              "存入": "+amount", "支出": "-amount"},
>                "constants": {"account": "BOC 012", "source": "BOC"}}
>             ]
>           }
>         "+col" / "-col" add / subtract a source column into one target column
>         (for separate deposit and withdrawal columns). Types: text, date (stored
>         YYYY-MM-DD), money (2 decimals, commas, brackets and "CR/DR" handled),
>         number, integer.
>         --folder holds the files; --db the SQLite file.
> Output: rows inserted into the table (created if missing, with a UNIQUE key so a
>         re-run never doubles rows), plus import_log.csv: file, rule, rows read,
>         inserted, duplicates skipped, rows rejected and why.
> 
> Example
>     python mapping_rules_import.py --rules bank_rules.json --folder statements --db finance.db
>     python mapping_rules_import.py --rules rules.json --folder in --db finance.db --dry-run
> 
> Dependencies: sqlite3, pandas, json (openpyxl to read Excel files)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--rules`，必須）
- JSON 對照規則檔，列明每種檔案嘅「來源欄名 → 資料庫欄名」

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- Excel / CSV 資料夾；欄名由規則檔嘅 map 決定

**3. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `fnmatch`, `json`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rules` | `-` | - |
| `--folder` | `-` | - |
| `--db` | `-` | - |
| `--dry-run` | `-` | - |
| `--log` | `import_log.csv` | - |

## 程式結構
- 函式 `def money(v)`（第 50 行）
- 函式 `def clean(v, typ, date_format)`（第 63 行）
- 函式 `def read_any(p)`（第 78 行）
- 函式 `def main()`（第 84 行）

## 執行方式
```powershell
python store/database/mapping_rules_import.py --rules <值> --folder <值>
```

---

## 客戶主檔 (Vendor/Customer Master) 模糊去重

- **檔案路徑**：`store/database/master_fuzzy_dedupe.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：161 行 · 7432 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
找出資料庫內相似名稱與電話嘅重複供應商或客戶。

> **程式碼內註解（Docstring）**：
> 客戶主檔 Vendor/Customer Master 模糊去重 (covers py2_db_06)
> 
> Input : --db SQLite file (read-only) and --table, or --file Excel/CSV.
>         --id-col, --name-col, --phone-col (optional), --threshold similarity
>         0-100 (default 88).
>         Names are compared after removing case, punctuation and legal-form words
>         (Limited, Ltd, Co, Company, Holdings, HK, 有限公司, 公司 ...), and letters
>         like "A.B.C." are joined to "ABC". Phones are compared on the last 8 digits.
> Output: Excel (--out) with
>           "Pairs"   record A, record B, name similarity, same phone, reason
>                     (SAME NAME / SIMILAR NAME / SAME PHONE)
>           "Groups"  records linked together into duplicate groups, with the
>                     lowest ID suggested as the one to keep
>         Nothing in the database is changed; merging is your decision.
> 
> Example
>     python master_fuzzy_dedupe.py --db fake_accounts.db --table customers --id-col customer_id --name-col name --phone-col phone
>     python master_fuzzy_dedupe.py --file vendor_master.xlsx --id-col "Vendor No" --name-col "Vendor Name" --threshold 92
> 
> Dependencies: sqlite3, difflib, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --id-col 填嘅欄名） | 必填 | `--id-col` |
| （你用 --name-col 填嘅欄名） | 必填 | `--name-col` |
| （你用 --phone-col 填嘅欄名） | 可選 | `--phone-col` |

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定，欄位同上

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `pathlib`, `re`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--file` | `-` | - |
| `--id-col` | `-` | - |
| `--name-col` | `-` | - |
| `--phone-col` | `-` | - |
| `--threshold` | `88` | - |
| `--out` | `master_duplicates.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 70 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def norm(name)`（第 81 行）
- 函式 `def digits(p)`（第 90 行）
- 函式 `def main()`（第 95 行）

## 執行方式
```powershell
python store/database/master_fuzzy_dedupe.py --db <值> --table <值>
```

---

## 遷移前後控制總數核對

- **檔案路徑**：`store/database/mig_control_totals.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：183 行 · 7894 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較舊系統同新系統各表列數、金額總和、最早及最遲日期，輸出通過或失敗結果。

> **程式碼內註解（Docstring）**：
> 遷移前後控制總數核對 (covers n300_py_061)
> 
> 比較舊系統同新系統各表列數、金額總和、最早及最遲日期，輸出通過或失敗結果。
> 
> Input :
>     --old        舊系統 Excel，每張工作表一個資料表（必填）
>     --new        新系統 Excel，工作表名同舊系統一樣（必填）
>     --tol        金額容忍差額（預設 0.01）
> Output:
>     Migration_Control.xlsx，每個表比較列數、數字欄總和、最早同最遲日期
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_control_totals.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--old`，必須）
- 每張工作表＝一個資料表；工作表名自由，但新舊要一樣；數字欄會自動計總數

**2. 全部工作表（名稱任意）**（參數 `--new`，必須）
- 工作表名同欄名要同舊系統檔一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統 Excel，每張工作表一個資料表（必填） |
| `--new` | `-` | 新系統 Excel，工作表名同舊系統一樣（必填） |
| `--tol` | `0.01` | 金額容忍差額 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def key(series)`（第 42 行）
- 函式 `def num(series)`（第 46 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 61 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 74 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 86 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 126 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 131 行）
- 函式 `def main()`（第 167 行）

## 執行方式
```powershell
python store/database/mig_control_totals.py --old <值> --new <值>
```

---

## 遷移日期格式日月倒轉偵測

- **檔案路徑**：`store/database/mig_date_swap.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：277 行 · 12613 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較舊新日期，搵出日月互換、相差一日時區問題同預設一九零零年日期。

> **程式碼內註解（Docstring）**：
> 遷移日期格式日月倒轉偵測 (covers n300_py_068)
> 
> 比較舊新日期，搵出日月互換、相差一日時區問題同預設一九零零年日期。
> 
> Input :
>     --old        舊系統資料表（必填）
>     --new        新系統資料表（必填）
>     --id         編號欄名（預設 ID）
>     --cols       要檢查嘅日期欄，用 ; 分隔（留空自動搵）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Date_Swap_Check.xlsx，工作表：Issues、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_date_swap.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- 日期欄可以用 --cols 指定，留空自動搵

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統資料表（必填） |
| `--new` | `-` | 新系統資料表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--cols` | `-` | 要檢查嘅日期欄，用 ; 分隔（留空自動搵） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 133 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 138 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 150 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 190 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 195 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 209 行）
- 函式 `def main()`（第 258 行）

## 執行方式
```powershell
python store/database/mig_date_swap.py --old <值> --new <值>
```

---

## 切換日 Delta 資料核對

- **檔案路徑**：`store/database/mig_delta_check.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：290 行 · 13043 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較首次遷移後至切換日新增、修改同刪除交易，確認差異檔冇漏載或重複載入。

> **程式碼內註解（Docstring）**：
> 切換日 Delta 資料核對 (covers n300_py_074)
> 
> 比較首次遷移後至切換日新增、修改同刪除交易，確認差異檔冇漏載或重複載入。
> 
> Input :
>     --base       首次遷移時嘅來源快照表（必填）
>     --final      切換日嘅來源最終表（必填）
>     --delta      實際載入嘅差異檔，要有編號欄同 Action 欄（I / U / D）（必填）
>     --id         編號欄名（預設 ID）
>     --ignore     唔比較嘅欄位，用 ; 分隔
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Delta_Check.xlsx，工作表：Issues、Expected Delta
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_delta_check.py --base base.xlsx --final final.xlsx --delta delta.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--base`，必須）
- 其他欄逐欄比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**2. 第一張工作表（名稱任意）**（參數 `--final`，必須）
- 欄名要同 base 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**3. 第一張工作表（名稱任意）**（參數 `--delta`，必須）
- Action 填 I / U / D；其他欄名要同 base 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |
| Action | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Action=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--base` | `-` | 首次遷移時嘅來源快照表（必填） |
| `--final` | `-` | 切換日嘅來源最終表（必填） |
| `--delta` | `-` | 實際載入嘅差異檔，要有編號欄同 Action 欄（I / U / D）（必填） |
| `--id` | `ID` | 編號欄名 |
| `--ignore` | `-` | 唔比較嘅欄位，用 ; 分隔 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 131 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 136 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 148 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 188 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 194 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 210 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 215 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 229 行）
- 函式 `def main()`（第 270 行）

## 執行方式
```powershell
python store/database/mig_delta_check.py --base <值> --final <值>
```

---

## 主從單據完整性核對

- **檔案路徑**：`store/database/mig_header_lines.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：257 行 · 11613 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查單頭同明細列數、總額同編號連結，列出冇明細單頭同搵唔到單頭嘅明細。

> **程式碼內註解（Docstring）**：
> 主從單據完整性核對 (covers n300_py_072)
> 
> 檢查單頭同明細列數、總額同編號連結，列出冇明細單頭同搵唔到單頭嘅明細。
> 
> Input :
>     --headers    單頭表，欄位：Document、Amount，可加 Lines（預期明細列數）（必填）
>     --lines      明細表，欄位：Document、Amount，可加 Line（必填）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Header_Lines_Check.xlsx，工作表：Issues、Totals
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_header_lines.py --headers headers.xlsx --lines lines.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--headers`，必須）
- 單頭表，欄位：Document、Amount，可加 Lines（預期明細列數）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Amount | 必填 | 金額 |
| Lines | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--lines`，必須）
- 明細表，欄位：Document、Amount，可加 Line

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Amount | 必填 | 金額 |
| Line | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--headers` | `-` | 單頭表，欄位：Document、Amount，可加 Lines（預期明細列數）（必填） |
| `--lines` | `-` | 明細表，欄位：Document、Amount，可加 Line（必填） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 120 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 132 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 172 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 178 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 183 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def sums(d, cols, amount)`（第 197 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 210 行）
- 函式 `def main()`（第 239 行）

## 執行方式
```powershell
python store/database/mig_header_lines.py --headers <值> --lines <值>
```

---

## 主檔遷移逐欄核對報告

- **檔案路徑**：`store/database/mig_master_compare.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：279 行 · 12725 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用舊新編號對照表核對客戶、供應商同產品每一欄，分開缺失、多出同值唔同。

> **程式碼內註解（Docstring）**：
> 主檔遷移逐欄核對報告 (covers n300_py_062)
> 
> 用舊新編號對照表核對客戶、供應商同產品每一欄，分開缺失、多出同值唔同。
> 
> Input :
>     --old        舊系統主檔表（必填）
>     --new        新系統主檔表（必填）
>     --id         編號欄名（預設 ID）
>     --xref       編號對照表，欄位：Old ID、New ID（編號冇改就留空）
>     --ignore     唔比較嘅欄位，用 ; 分隔
>     --tol        數字容忍差額（預設 0）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Master_Compare.xlsx，工作表：Summary、Differences、Missing、Extra
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_master_compare.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- 其他欄逐欄比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣；唔同就用欄位對照表或者 --map

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**3. 第一張工作表（名稱任意）**（參數 `--xref`，可選）
- 編號對照表，欄位：Old ID、New ID（編號冇改就留空）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old ID | 必填 | - |
| New ID | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Old ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統主檔表（必填） |
| `--new` | `-` | 新系統主檔表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--xref` | `-` | 編號對照表，欄位：Old ID、New ID（編號冇改就留空） |
| `--ignore` | `-` | 唔比較嘅欄位，用 ; 分隔 |
| `--tol` | `0` | 數字容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 132 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 137 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 149 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 189 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 195 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 211 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 216 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 230 行）
- 函式 `def main()`（第 258 行）

## 執行方式
```powershell
python store/database/mig_master_compare.py --old <值> --new <值>
```

---

## 遷移程式拒絕檔原因彙總

- **檔案路徑**：`store/database/mig_reject_summary.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：208 行 · 10209 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
合併多個錯誤檔，按原因、表同欄位歸類，列出每類例子同要處理列數。

> **程式碼內註解（Docstring）**：
> 遷移程式拒絕檔原因彙總 (covers n300_py_070)
> 
> 合併多個錯誤檔，按原因、表同欄位歸類，列出每類例子同要處理列數。
> 
> Input :
>     --folder     拒絕檔資料夾（Excel / CSV，欄位：Reason，可加 Table、Field、ID、Value）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Reject_Summary.xlsx，工作表：Summary（同類原因歸一）、By File、All
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_reject_summary.py --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 拒絕檔資料夾；冇 Reason 欄嘅檔案會略過

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Reason | 必填 | - |
| Table | 可選 | - |
| Field | 可選 | - |
| ID | 可選 | 編號、Req ID、需求編號、Requirement ID |
| Value | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Reason=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 拒絕檔資料夾（Excel / CSV，欄位：Reason，可加 Table、Field、ID、Value）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 40 行）
- 函式 `def txt(v)`（第 45 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 54 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 97 行）
- 函式 `def out_path(out, src, name)`（第 108 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 120 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 160 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/database/mig_reject_summary.py --folder <值> --map <值>
```

---

## 多輪試遷移結果比較表

- **檔案路徑**：`store/database/mig_round_compare.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：217 行 · 10362 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每輪列數、錯誤數同差額並排，顯示改善或者倒退嘅資料範圍。

> **程式碼內註解（Docstring）**：
> 多輪試遷移結果比較表 (covers n300_py_071)
> 
> 將每輪列數、錯誤數同差額並排，顯示改善或者倒退嘅資料範圍。
> 
> Input :
>     --rounds     各輪結果表，欄位：Round、Table、Rows、Errors，可加 Expected Rows、Difference（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Migration_Rounds.xlsx，工作表：Compare（最近兩輪改善或倒退）、Errors、Rows
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_round_compare.py --rounds rounds.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--rounds`，必須）
- 各輪結果表，欄位：Round、Table、Rows、Errors，可加 Expected Rows、Difference

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Round | 必填 | 輪次、Cycle |
| Table | 必填 | - |
| Rows | 必填 | - |
| Errors | 必填 | - |
| Expected Rows | 可選 | - |
| Difference | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Round=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rounds` | `-` | 各輪結果表，欄位：Round、Table、Rows、Errors，可加 Expected Rows、Difference（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def num(series)`（第 102 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 117 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 129 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 169 行）
- 函式 `def main()`（第 201 行）

## 執行方式
```powershell
python store/database/mig_round_compare.py --rounds <值> --map <值>
```

---

## 遷移抽樣核對表產生器

- **檔案路徑**：`store/database/mig_sample_sheet.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：297 行 · 13290 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按金額、類型同特殊狀態分層抽樣，產生附舊新值並排同簽核欄嘅人手核對表。

> **程式碼內註解（Docstring）**：
> 遷移抽樣核對表產生器 (covers n300_py_073)
> 
> 按金額、類型同特殊狀態分層抽樣，產生附舊新值並排同簽核欄嘅人手核對表。
> 
> Input :
>     --old        舊系統資料表（必填）
>     --new        新系統資料表（必填）
>     --id         編號欄名（預設 ID）
>     --amount-col 金額欄名（預設 Amount）
>     --type-col   類型欄名（按類型分層）
>     --status-col 狀態欄名
>     --special    必抽狀態，用 ; 分隔，例如 Blocked;On-Hold
>     --count      抽樣數量（預設 30）
>     --seed       隨機種子（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Migration_Sample.xlsx，工作表：Check Sheet（舊新值並排同簽核欄）、Sample（抽中原因）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_sample_sheet.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |
| Amount | 可選 | `--amount-col` |
| （你用 --type-col 填嘅欄名） | 可選 | `--type-col` |
| （你用 --status-col 填嘅欄名） | 可選 | `--status-col` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統資料表（必填） |
| `--new` | `-` | 新系統資料表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--amount-col` | `Amount` | 金額欄名 |
| `--type-col` | `-` | 類型欄名（按類型分層） |
| `--status-col` | `-` | 狀態欄名 |
| `--special` | `-` | 必抽狀態，用 ; 分隔，例如 Blocked;On-Hold |
| `--count` | `30` | 抽樣數量 |
| `--seed` | `1` | 隨機種子 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 50 行）
- 函式 `def txt(v)`（第 55 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 64 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 122 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 135 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 140 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 152 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 192 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 198 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 214 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 219 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 233 行）
- 函式 `def main()`（第 273 行）

## 執行方式
```powershell
python store/database/mig_sample_sheet.py --old <值> --new <值>
```

---

## 遷移後文字截斷偵測

- **檔案路徑**：`store/database/mig_truncation.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：283 行 · 12726 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較舊新文字長度，搵出被截短、中文變問號、空格或換行遺失嘅欄位。

> **程式碼內註解（Docstring）**：
> 遷移後文字截斷偵測 (covers n300_py_069)
> 
> 比較舊新文字長度，搵出被截短、中文變問號、空格或換行遺失嘅欄位。
> 
> Input :
>     --old        舊系統資料表（必填）
>     --new        新系統資料表（必填）
>     --id         編號欄名（預設 ID）
>     --cols       要檢查嘅文字欄，用 ; 分隔（留空檢查全部共同欄）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Truncation_Check.xlsx，工作表：Issues、Fields（各欄最長字數同可疑上限）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_truncation.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- 文字欄可以用 --cols 指定，留空檢查全部共同欄

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊系統表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統資料表（必填） |
| `--new` | `-` | 新系統資料表（必填） |
| `--id` | `ID` | 編號欄名 |
| `--cols` | `-` | 要檢查嘅文字欄，用 ; 分隔（留空檢查全部共同欄） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 102 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 117 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 130 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 135 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 147 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 187 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 193 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 209 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 214 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 228 行）
- 函式 `def main()`（第 264 行）

## 執行方式
```powershell
python store/database/mig_truncation.py --old <值> --new <值>
```

---

## 舊新編號對照表品質檢查

- **檔案路徑**：`store/database/mig_xref_quality.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：219 行 · 10493 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查一個舊編號對多個新編號、漏對應、重複同已停用項目，遷移前先攔截。

> **程式碼內註解（Docstring）**：
> 舊新編號對照表品質檢查 (covers n300_py_067)
> 
> 檢查一個舊編號對多個新編號、漏對應、重複同已停用項目，遷移前先攔截。
> 
> Input :
>     --xref       對照表，欄位：Old ID、New ID（必填）
>     --old        舊系統編號清單，欄位：ID，可加 Status
>     --new        新系統編號清單，欄位：ID，可加 Status
>     --inactive   視為停用嘅狀態（預設 Inactive;Blocked;停用;凍結）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Xref_Quality.xlsx，工作表：Issues、Merges（多個舊編號合併做一個）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_xref_quality.py --xref xref.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--xref`，必須）
- 對照表，欄位：Old ID、New ID

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old ID | 必填 | - |
| New ID | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--old`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Status | 可選 | 狀態 |

**3. 第一張工作表（名稱任意）**（參數 `--new`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Status | 可選 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Old ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--xref` | `-` | 對照表，欄位：Old ID、New ID（必填） |
| `--old` | `-` | 舊系統編號清單，欄位：ID，可加 Status |
| `--new` | `-` | 新系統編號清單，欄位：ID，可加 Status |
| `--inactive` | `Inactive;Blocked;停用;凍結` | 視為停用嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def many(v)`（第 104 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/database/mig_xref_quality.py --xref <值> --old <值>
```

---

## 資料庫重複主鍵 / 孤兒紀錄檢查

- **檔案路徑**：`store/database/orphan_check.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：96 行 · 4587 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查兩表外鍵關聯是否完整，列出無對應主檔嘅紀錄。

> **程式碼內註解（Docstring）**：
> Referential checks between a master table and a detail table (covers py_db_09).
> 
> Examples of what it catches:
>   * GL lines whose account code is not in the chart of accounts
>   * invoices whose customer is not in the customer master
>   * duplicate primary keys in the master (two vendors with the same code)
>   * master records never used (dormant vendors / accounts) - optional
> Input : two tables in a SQLite DB (--db), or two Excel/CSV files
>         (loaded into an in-memory database).
>           --master  table/file   --master-key  column(s) e.g. "account"
>           --detail  table/file   --detail-key  column(s) e.g. "acct_code"
>         Composite keys: "entity,account" on both sides (same order).
> Output: Excel with "Orphans" (detail rows with no master), "Duplicate keys"
>         (in the master), "Unused master" (--unused) and "Summary".
> Keys are compared as trimmed upper-case text so 1001 and "1001 " match.
> 
> Example
>     python orphan_check.py --db finance.db --master coa --master-key account --detail gl --detail-key account
>     python orphan_check.py --master vendor_master.xlsx --master-key "Vendor Code" --detail ap_invoices.xlsx --detail-key Vendor --unused
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）
- 主檔；用 --db 時就填資料表名

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --master-key 填嘅欄名） | 必填 | `--master-key` |

**2. 第一張工作表（名稱任意）**（參數 `--detail`，必須）
- 明細；用 --db 時就填資料表名

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --detail-key 填嘅欄名） | 必填 | `--detail-key` |

**3. 唔係工作表**（參數 `--db`，可選）
- 改用資料庫時：SQLite 檔

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `dups.to_excel()` 輸出報表或檔案
- `orphans.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `summary.to_excel()` 輸出報表或檔案
- `unused.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | SQLite database (omit when using files) |
| `--master` | `-` | - |
| `--master-key` | `-` | - |
| `--detail` | `-` | - |
| `--detail-key` | `-` | - |
| `--unused` | `-` | - |
| `--out` | `Orphan_Check.xlsx` | - |

## 程式結構
- 函式 `def load(con, src, name)`（第 31 行）
- 函式 `def keyexpr(alias, cols)`（第 40 行）
- 函式 `def main()`（第 44 行）

## 執行方式
```powershell
python store/database/orphan_check.py --db <值> --master <值>
```

---

## 參數表改動前後追蹤

- **檔案路徑**：`store/database/param_change_track.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：293 行 · 13249 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較每輪 UAT 前後設定表快照，列出改動欄位、舊值新值同受影響模組。

> **程式碼內註解（Docstring）**：
> 參數表改動前後追蹤 (covers n300_py_103)
> 
> 比較每輪 UAT 前後設定表快照，列出改動欄位、舊值新值同受影響模組。
> 
> Input :
>     --before     改動前設定表快照（Excel 可以有多張工作表）（必填）
>     --after      改動後設定表快照（必填）
>     --id         鍵值欄名，用 ; 分隔（預設 Key）
>     --impact     影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）
>     --round      輪次名稱
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Param_Changes.xlsx，工作表：Changes、By Module
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python param_change_track.py --before before.xlsx --after after.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--before`，必須）
- 每張工作表＝一個設定表；前後工作表名要一樣；鍵值欄用 --keys 指定

**2. 全部工作表（名稱任意）**（參數 `--after`，必須）
- 工作表名同欄名要同改動前一樣

**3. 第一張工作表（名稱任意）**（參數 `--impact`，可選）
- 影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Module | 必填 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--before` | `-` | 改動前設定表快照（Excel 可以有多張工作表）（必填） |
| `--after` | `-` | 改動後設定表快照（必填） |
| `--id` | `Key` | 鍵值欄名，用 ; 分隔 |
| `--impact` | `-` | 影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名） |
| `--round` | `-` | 輪次名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 131 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 136 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 148 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 188 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 194 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 210 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 215 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 229 行）
- 函式 `def main()`（第 273 行）

## 執行方式
```powershell
python store/database/param_change_track.py --before <值> --after <值>
```

---

## 資料庫結構 (Schema) 自動產生中文 MD

- **檔案路徑**：`store/database/schema_to_markdown.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：93 行 · 4362 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描 `.db` 所有資料表、欄位與索引並寫成說明文件。

> **程式碼內註解（Docstring）**：
> Write a Chinese (zh-hk) Markdown data dictionary for a SQLite database (covers py_db_07).
> 
> Scans every table and view and writes:
>   * 概覽: database file, size, date, table list with row counts
>   * per table: columns (name, type, NOT NULL, default, primary key),
>     foreign keys, indexes (unique or not, columns), row count,
>     3 sample values per column (--no-samples to leave out, e.g. for
>     personal data), and an empty "說明" column for you to fill in
>   * views with their SQL
> Output: <db name>_schema.md (UTF-8). Open in VS Code / Typora / Obsidian,
>         or paste into Confluence / Notion.
> 
> Example
>     python schema_to_markdown.py --db finance.db
>     python schema_to_markdown.py --db finance.db --no-samples --out docs/finance_schema.md
> 
> Dependencies: sqlite3 (standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--out` | `-` | - |
| `--no-samples` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 27 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def q(con, sql, args)`（第 32 行）
- 函式 `def esc(v, n)`（第 36 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/database/schema_to_markdown.py --db <值> --out <值>
```

---

## 資料庫歷史快照自動滾動清理

- **檔案路徑**：`store/database/snapshot_rotation.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：93 行 · 4234 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
保留最近 30 日同每月月底備份，自動整理舊快照。

> **程式碼內註解（Docstring）**：
> 資料庫歷史快照自動滾動清理 (covers py2_db_07)
> 
> Keeps: every snapshot from the last --keep-days days (default 30), plus the
> last snapshot of each month (month-end copy) for --keep-months months (default
> 24; 0 = keep all month-ends). Everything else is "old".
> 
> Input : --folder with backup files, --pattern (default "*.db"). The snapshot date
>         is read from the file name (20261219, 2026-12-19, 2026_12_19); files
>         without a date in the name use their last-modified date.
> Output: a plan printed on screen and saved as rotation_plan.csv in the folder:
>         file, date, KEEP / OLD and the reason.
>         Nothing is changed unless you add --apply. With --apply the OLD files
>         are MOVED into a sub-folder "_old_snapshots" (not deleted), so you can
>         check them and delete that folder yourself.
> 
> Example
>     python snapshot_rotation.py --folder D:\Backups\ledger
>     python snapshot_rotation.py --folder backups --pattern "ledger_*.db" --keep-days 14 --keep-months 12 --apply
> 
> Dependencies: none (pathlib, datetime are in the standard library)

**自動推斷主要動作**：
- 搬移 / 重新整理檔案

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 資料庫備份檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `shutil.move()` 搬移檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`, `shutil`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--pattern` | `*.db` | - |
| `--keep-days` | `30` | - |
| `--keep-months` | `24` | - |
| `--today` | `-` | YYYY-MM-DD (for testing) |
| `--apply` | `-` | move OLD files into _old_snapshots |

## 程式結構
- 函式 `def snap_date(p)`（第 33 行）
- 函式 `def main()`（第 43 行）

## 自動檢查注意點
- ⚠️ 會實際搬移檔案（`shutil.move`），執行前建議確認目標路徑。

## 執行方式
```powershell
python store/database/snapshot_rotation.py --folder <值> --pattern <值>
```

---

## SQL 語句批次執行器（讀 `.sql` 檔）

- **檔案路徑**：`store/database/sql_batch_runner.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：96 行 · 4039 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
順序執行資料夾內所有 `.sql` 腳本並匯出執行紀錄。

> **程式碼內註解（Docstring）**：
> SQL 語句批次執行器 讀 .sql 檔 (covers py2_db_09)
> 
> Input : --db SQLite file and --folder of .sql scripts. Files run in name order
>         (use 01_create.sql, 02_load.sql, ... to set the order).
>         Each file runs inside its own transaction: if a statement fails, that
>         whole file is rolled back. By default the run stops at the first failed
>         file; --continue goes on with the next files.
>         --dry-run only lists what would run. --backup copies the database to
>         <db>_before_<time>.db first (recommended).
> Output: run log CSV (--log, default sql_batch_log.csv, appended): time, file,
>         statements, rows changed, seconds, OK / FAILED / ROLLED BACK, error.
> 
> Example
>     python sql_batch_runner.py --db ledger.db --folder month_end_sql --backup
>     python sql_batch_runner.py --db test.db --folder sql --continue --dry-run
> 
> Dependencies: none (sqlite3 is in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- .sql 檔資料夾

**2. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--folder` | `-` | - |
| `--continue` | `-` | - |
| `--dry-run` | `-` | - |
| `--backup` | `-` | - |
| `--log` | `sql_batch_log.csv` | - |

## 程式結構
- 函式 `def statements(text)`（第 28 行）
- 函式 `def main()`（第 41 行）

## 執行方式
```powershell
python store/database/sql_batch_runner.py --db <值> --folder <值>
```

---

## SQL 查詢耗時與效能記錄器

- **檔案路徑**：`store/database/sql_query_timer.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：99 行 · 4324 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量跑 SQL 測試腳本並記錄每條查詢嘅執行秒數。

> **程式碼內註解（Docstring）**：
> SQL 查詢耗時與效能記錄器 (covers py2_db_02)
> 
> Input : --db the SQLite file, and --sql-file (repeatable) or --folder of .sql files.
>         A .sql file may hold several queries separated by ";". Put
>         "-- name: Monthly sales" on the line before a query to name it.
>         The database is opened READ-ONLY unless you add --write, so timing a
>         query can never change your data. --repeat N runs each query N times.
> Output: CSV log (--log, default sql_timing_log.csv, appended each run):
>           run time, file, query name, rows returned, min / avg / max seconds,
>           the query plan (EXPLAIN QUERY PLAN) and any error.
>         Also printed on screen, slowest first.
> 
> Example
>     python sql_query_timer.py --db ledger.db --sql-file reports.sql --repeat 5
>     python sql_query_timer.py --db ledger.db --folder sql_tests --log timing.csv
> 
> Dependencies: none (sqlite3, time, csv are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--sql-file`，同其他來源揀一樣）
- .sql 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- .sql 檔資料夾

**3. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--sql-file` | `-` | - |
| `--folder` | `-` | - |
| `--repeat` | `3` | - |
| `--write` | `-` | open read-write (needed for INSERT/UPDATE tests) |
| `--log` | `sql_timing_log.csv` | - |

## 程式結構
- 函式 `def split_queries(text)`（第 29 行）
- 函式 `def main()`（第 48 行）

## 執行方式
```powershell
python store/database/sql_query_timer.py --db <值> --sql-file <值>
```

---

## SQLite 資料庫自動備份與版本命名

- **檔案路徑**：`store/database/sqlite_backup.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：74 行 · 2839 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
安全建立帶日期戳記嘅 `.db` 備份檔並保留最近 N 份。

> **程式碼內註解（Docstring）**：
> Safe, dated SQLite backups that keep the last N copies (covers py_db_03).
> 
> Uses SQLite's own online backup API (sqlite3.Connection.backup), so the copy
> is consistent even if another program is writing to the database at the
> time - unlike a plain file copy. After the copy, PRAGMA integrity_check is
> run on the backup; a bad copy is deleted and the script exits with an error.
> 
> Backup name: <backup-dir>/<db name>_YYYYMMDD_HHMMSS.db
> --keep N    keeps the newest N backups of this database (default 14)
> --zip       also stores the backup zipped (shutil.make_archive) to save space
> 
> Example
>     python sqlite_backup.py --db finance.db
>     python sqlite_backup.py --db D:\data\ledger.db --backup-dir E:\backup --keep 30 --zip
> 
> Schedule it with Windows Task Scheduler (daily) for automatic backups.
> 
> Dependencies: sqlite3, shutil (standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `shutil`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--backup-dir` | `backup` | - |
| `--keep` | `14` | - |
| `--zip` | `-` | - |

## 程式結構
- 函式 `def main()`（第 30 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`dst_path.unlink`），請小心使用。
- ⚠️ 包含刪除檔案/資料夾操作（`old.unlink`），請小心使用。

## 執行方式
```powershell
python store/database/sqlite_backup.py --db <值> --backup-dir <值>
```

---

## 兩份 SQLite 資料庫差異比較工具

- **檔案路徑**：`store/database/sqlite_db_compare.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：142 行 · 7394 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對兩個 `.db` 檔案嘅資料表結構與紀錄筆數差異。

> **程式碼內註解（Docstring）**：
> 兩份 SQLite 資料庫差異比較工具 (covers py2_db_01)
> 
> Input : two SQLite files, --a old.db --b new.db (both opened read-only).
>         Optional --key "table=col1,col2" (repeatable) to also compare the rows of
>         that table by its key columns.
> Output: Excel (--out) with
>           "Tables"   each table: in A / in B, row count in A and B, difference
>           "Columns"  columns only in A, only in B, or with a different type
>           "Indexes"  indexes only in one database
>           "Rows <table>" (when --key given) rows only in A, only in B, and rows
>                      whose values changed (with the changed columns listed)
> 
> Example
>     python sqlite_db_compare.py --a ledger_2026_11.db --b ledger_2026_12.db
>     python sqlite_db_compare.py --a old.db --b new.db --key "invoices=invoice_no" --key "lines=invoice_no,line_no"
> 
> Dependencies: sqlite3 (standard library), pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--a`，必須）
- 舊 SQLite 資料庫

**2. 唔係工作表**（參數 `--b`，必須）
- 新 SQLite 資料庫

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--a` | `-` | - |
| `--b` | `-` | - |
| `--key` | `-` | "table=col1,col2" |
| `--out` | `db_compare.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 26 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 54 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 65 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def ro(path)`（第 74 行）
- 函式 `def schema(con)`（第 78 行）
- 函式 `def main()`（第 86 行）

## 執行方式
```powershell
python store/database/sqlite_db_compare.py --a <值> --b <值>
```

---

## SQLite 轉存 JSON / SQL Dump 匯出器

- **檔案路徑**：`store/database/sqlite_export_json_sql.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：75 行 · 3719 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵將指定資料表匯出為可移植嘅 `.json` 或 `.sql` 檔。

> **程式碼內註解（Docstring）**：
> SQLite 轉存 JSON / SQL Dump 匯出器 (covers py2_db_04)
> 
> Input : --db the SQLite file (opened read-only), --tables "a,b" (default: all
>         tables), --format json | sql | both.
> Output: in --out-dir (default "<db name>_export"):
>           json: one <table>.json per table, a list of rows ({column: value}),
>                 UTF-8, Chinese kept readable; BLOB values are written as hex
>           sql:  <db name>.sql with CREATE TABLE / INSERT statements for the chosen
>                 tables (and their indexes), which rebuilds them in any SQLite with
>                 sqlite3 new.db < file.sql
>         A summary of rows exported per table is printed.
> 
> Example
>     python sqlite_export_json_sql.py --db ledger.db --format both
>     python sqlite_export_json_sql.py --db ledger.db --tables "invoices,payments" --format json --out-dir share
> 
> Dependencies: none (sqlite3, json are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `write_text()` 輸出報表或檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `json`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--tables` | `-` | - |
| `--format` | `json` | - |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def main()`（第 26 行）

## 執行方式
```powershell
python store/database/sqlite_export_json_sql.py --db <值> --tables <值>
```

---

## SQLite 查詢結果一鍵匯出多表 Excel

- **檔案路徑**：`store/database/sqlite_query_to_excel.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：123 行 · 5323 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
執行指定 SQL 查詢並輸出格式化 Excel 報表。

> **程式碼內註解（Docstring）**：
> Run SQL queries on a SQLite database and export each result to its own Excel sheet (covers py_db_02).
> 
> Queries come from --sql "SELECT ..." (repeatable) or --sql-file report.sql.
> In a .sql file separate queries with ";" and name the sheet with a comment
> line just above each query:
>         -- sheet: AR by customer
>         SELECT customer, SUM(amount) AS total FROM ar GROUP BY customer;
>         -- sheet: Big items
>         SELECT * FROM gl WHERE ABS(amount) > 100000;
> Parameters: write :as_at in the SQL and pass --param as_at=2026-12-31.
> Output: one .xlsx; each sheet has a bold frozen header, auto widths,
>         number format #,##0.00 for decimals, a filter, and a TOTAL row for
>         numeric columns (--no-totals to skip). A "Queries" sheet keeps the
>         SQL used, row counts and run time (audit trail).
> Only SELECT / WITH statements are run (the database is opened read-only).
> 
> Example
>     python sqlite_query_to_excel.py --db finance.db --sql-file month_end.sql --out MonthEnd.xlsx
>     python sqlite_query_to_excel.py --db gl.db --sql "SELECT account, SUM(amount) FROM gl GROUP BY 1"
> 
> Dependencies: sqlite3, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫

**2. 唔係工作表**（參數 `--sql-file`，同其他來源揀一樣）
- .sql 檔；或者用 --sql

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `sqlite3`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--sql` | `-` | - |
| `--sql-file` | `-` | - |
| `--param` | `-` | name=value for :name in SQL |
| `--no-totals` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def parse_sql_file(text)`（第 37 行）
- 函式 `def main()`（第 57 行）

## 執行方式
```powershell
python store/database/sqlite_query_to_excel.py --db <值> --sql <值>
```

---

## 測試資料用量登記與防重用工具

- **檔案路徑**：`store/database/uat_data_registry.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：151 行 · 7099 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 SQLite 記錄測試編號、使用人同個案，避免兩個測試員用同一張發票或訂單。

> **程式碼內註解（Docstring）**：
> 測試資料用量登記與防重用工具 (covers n300_py_024)
> 
> 用 SQLite 記錄測試編號、使用人同個案，避免兩個測試員用同一張發票或訂單。
> 
> Input :
>     --db         登記資料庫（SQLite），會重複使用同一個檔案（預設 uat_data.db）
>     --action     list 查詢、claim 領取、release 歸還（預設 list）
>     --keys       測試資料編號，用 ; 分隔
>     --user       使用人
>     --case       個案編號
> Output:
>     claim / release 會更新資料庫；list 輸出 UAT_Data_Usage.xlsx
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_data_registry.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，可選）
- SQLite 登記資料庫，第一次用會自動建立

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `uat_data.db` | 登記資料庫（SQLite），會重複使用同一個檔案 |
| `--action` | `list` | list 查詢、claim 領取、release 歸還 |
| `--keys` | `-` | 測試資料編號，用 ; 分隔 |
| `--user` | `-` | 使用人 |
| `--case` | `-` | 個案編號 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 31 行）
- 函式 `def txt(v)`（第 36 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 45 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 50 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 62 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 102 行）
- 函式 `def main()`（第 136 行）

## 執行方式
```powershell
python store/database/uat_data_registry.py --db <值> --action <值>
```

---

## 正式資料抽樣並保留關聯關係

- **檔案路徑**：`store/database/uat_sample_with_links.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：173 行 · 7804 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由多張表抽取少量客戶同相關單據，保留主從關係並替換識別資料，輸出小型測試集。

> **程式碼內註解（Docstring）**：
> 正式資料抽樣並保留關聯關係 (covers n300_py_026)
> 
> 由多張表抽取少量客戶同相關單據，保留主從關係並替換識別資料，輸出小型測試集。
> 
> Input :
>     --book       多張表嘅 Excel，每張工作表一個資料表（必填）
>     --root       起點表名，例如 Customers（必填）
>     --links      關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填）
>     --count      起點表抽幾多列（預設 20）
>     --mask       要替換嘅欄，格式 表.欄，用 ; 分隔
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Sample.xlsx，保留全部關聯資料；同一個原值會變同一個替代值
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_sample_with_links.py --book book.xlsx --root root.xlsx --links links.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--book`，必須）
- 每張工作表＝一個資料表，名稱同欄名要同 --root、--links 填嘅一樣，例如 Invoices.CustID=Customers.CustID

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--book` | `-` | 多張表嘅 Excel，每張工作表一個資料表（必填） |
| `--root` | `-` | 起點表名，例如 Customers（必填） |
| `--links` | `-` | 關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填） |
| `--count` | `20` | 起點表抽幾多列 |
| `--mask` | `-` | 要替換嘅欄，格式 表.欄，用 ; 分隔 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def txt(v)`（第 35 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def key(series)`（第 44 行）
- 函式 `def many(v)`（第 48 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 53 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 65 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 105 行）
- 函式 `def main()`（第 154 行）

## 執行方式
```powershell
python store/database/uat_sample_with_links.py --book <值> --root <值>
```

---

## 大量交易壓力測試檔產生器

- **檔案路徑**：`store/database/uat_volume_csv.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：84 行 · 3046 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
分批寫出十萬至一百萬列 CSV 而唔佔滿記憶體，附列數同金額控制總數。

> **程式碼內註解（Docstring）**：
> 大量交易壓力測試檔產生器 (covers n300_py_023)
> 
> 分批寫出十萬至一百萬列 CSV 而唔佔滿記憶體，附列數同金額控制總數。
> 
> Input :
>     --rows       列數（預設 100000）
>     --customers  客戶數目（預設 1000）
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Volume.csv 同 UAT_Volume_control.json（列數、總額、SHA-256）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_volume_csv.py
> 
> Dependencies: 標準庫

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `q.write_text()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `json`, `os`, `pathlib`, `random`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rows` | `100000` | 列數 |
| `--customers` | `1000` | 客戶數目 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def out_path(out, src, name)`（第 34 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 46 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/database/uat_volume_csv.py --rows <值> --customers <值>
```

---

## 動態下拉選單 (Data Validation) 批量加入

- **檔案路徑**：`store/excel/add_dropdowns.py`
- **分類**：📊 Excel / 對數
- **規模**：112 行 · 4808 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
為輸入範本嘅科目或部門欄位自動套用標準下拉清單。

> **程式碼內註解（Docstring）**：
> 動態下拉選單 Data Validation 批量加入 (covers py2_xl_05)
> 
> Input : --file input template (.xlsx), and the lists, either
>           a sheet in the same file (default "Lists"): each column is one list,
>           row 1 = list name, e.g. "Accounts", "Departments", "Tax Codes"
>           or --lists-file another Excel file laid out the same way (the lists are
>           copied into a hidden "Lists" sheet in the output)
>         and one --rule per range:  "Sheet!C2:C500=Accounts"
>         (whole column without a sheet name: "C2:C500=Accounts" uses the first sheet)
>         --strict blocks typing anything not in the list (default: warning only).
> Output: copy of the template (--out, default "<name>_dropdowns.xlsx") with
>         a named range for each list (e.g. LIST_Accounts) sized to the list, so
>         you can add items by extending the Lists column and the named range,
>         and the drop-down on each rule's range with an input hint and error alert.
> 
> Example
>     python add_dropdowns.py --file je_template.xlsx --rule "JE!C2:C1000=Accounts" --rule "JE!D2:D1000=Departments"
>     python add_dropdowns.py --file claim_form.xlsx --lists-file master_lists.xlsx --rule "B5:B50=Expense Types" --strict
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 要加下拉選單嘅活頁簿；套用範圍用 --rule 指定，例如 Sheet1!C2:C500=Accounts

**2. Lists**（參數 `--file`，必須）
- 每欄一個清單，第 1 列係清單名；工作表名用 --lists-sheet 改

**3. Lists**（參數 `--lists-file`，可選）
- 清單放喺另一個檔案先需要，格式同上

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--lists-sheet` | `Lists` | - |
| `--lists-file` | `-` | - |
| `--rule` | `-` | "Sheet!C2:C500=ListName" |
| `--strict` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 34 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def read_lists(ws)`（第 39 行）
- 函式 `def add_name(wb, name, ref)`（第 54 行）
- 函式 `def main()`（第 61 行）

## 執行方式
```powershell
python store/excel/add_dropdowns.py --file <值> --lists-sheet <值>
```

---

## 金額大寫英文 / 繁體中文自動轉換欄

- **檔案路徑**：`store/excel/amount_in_words.py`
- **分類**：📊 Excel / 對數
- **規模**：206 行 · 8001 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動將發票總額轉換為支票/正式收據大寫文字。

> **程式碼內註解（Docstring）**：
> 金額大寫英文 / 繁體中文自動轉換欄 (covers py2_xl_06)
> 
> Input : --input Excel/CSV and --amount-col (e.g. "Total"). Or one amount on the
>         command line with --amount 12345.67 to just print it.
>         --currency for the English wording (default "HONG KONG DOLLARS"),
>         --cn-prefix for the Chinese (default "港幣").
> Output: the file with two new columns next to the amount:
>           "Amount in Words (EN)"  HONG KONG DOLLARS TWELVE THOUSAND THREE HUNDRED
>                                   AND FORTY-FIVE AND CENTS SIXTY-SEVEN ONLY
>           "金額大寫"               港幣壹萬貳仟叁佰肆拾伍元陸角柒分
>                                   (whole dollars end with 整)
>         saved as <name>_words.xlsx. Amounts are rounded to 2 decimals first;
>         negative amounts get "MINUS" / "負"; blank or text cells are left blank.
> 
> Example
>     python amount_in_words.py --amount 12345.67
>     python amount_in_words.py --input cheques.xlsx --amount-col Amount
>     python amount_in_words.py --input receipts.csv --amount-col Total --currency "US DOLLARS" --cn-prefix 美元
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 只轉一個金額可以唔使檔案，用 --amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --amount-col 填嘅欄名） | 必填 | `--amount-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--amount-col` | `-` | - |
| `--amount` | `-` | - |
| `--currency` | `HONG KONG DOLLARS` | - |
| `--cn-prefix` | `港幣` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def below_1000(n)`（第 91 行）
- 函式 `def en_int(n)`（第 105 行）
- 函式 `def to_en(amount, currency)`（第 120 行）
- 函式 `def cn_section(n)`（第 131 行）
- 函式 `def to_cn(amount, prefix)`（第 145 行）
- 函式 `def main()`（第 180 行）

## 執行方式
```powershell
python store/excel/amount_in_words.py --input <值> --amount-col <值>
```

---

## 審批流程歷史核對

- **檔案路徑**：`store/excel/approval_history_check.py`
- **分類**：📊 Excel / 對數
- **規模**：267 行 · 12319 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用系統審批紀錄核對人員次序、額度同自行審批情況，列出違反流程嘅單據。

> **程式碼內註解（Docstring）**：
> 審批流程歷史核對 (covers n300_py_096)
> 
> 用系統審批紀錄核對人員次序、額度同自行審批情況，列出違反流程嘅單據。
> 
> Input :
>     --log        審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action（必填）
>     --limits     額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Approval_History_Check.xlsx，列出自行審批、超出額度、次序錯同跳級
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python approval_history_check.py --log log.xlsx --limits limits.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Amount | 必填 | 金額 |
| Step | 必填 | - |
| Approver | 必填 | - |
| Date | 必填 | 日期 |
| Creator | 可選 | - |
| Action | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--limits`，必須）
- 額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Approver | 必填 | - |
| Limit | 必填 | - |
| Level | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 審批紀錄表，欄位：Document、Amount、Step、Approver、Date，可加 Creator、Action（必填） |
| `--limits` | `-` | 額度表，欄位：Approver、Limit（留空代表冇上限），可加 Level（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 131 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 143 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 183 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 189 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 194 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 208 行）
- 函式 `def main()`（第 250 行）

## 執行方式
```powershell
python store/excel/approval_history_check.py --log <值> --limits <值>
```

---

## 銀行存款餘額調節表 (Bank Rec Template)

- **檔案路徑**：`store/excel/bank_reconciliation.py`
- **分類**：📊 Excel / 對數
- **規模**：169 行 · 7747 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動匯總未兌現支票與在途存款，輸出標準調節表。

> **程式碼內註解（Docstring）**：
> Bank reconciliation statement (covers py_acc_09).
> 
> Matches the cash book (ledger) against the bank statement and builds the
> standard reconciliation:
> 
>     Balance per bank statement
>     + Deposits in transit        (in the cash book, not yet on the statement)
>     - Outstanding (unpresented) cheques / payments
>     = Adjusted bank balance
>     Balance per cash book
>     + / - items on the statement not yet in the cash book (bank charges,
>           interest, direct credits) -> adjust the books
>     = Adjusted book balance        -> must equal the adjusted bank balance
> 
> Matching (in this order, each line used once):
>     1. same cheque / reference number and same amount
>     2. same amount and dates within --days (default 5)
> Input : two Excel/CSV files, each with Date, Description, Amount
>         (+ receipts / - payments, as seen from the company), optional Ref.
>         Or use Deposit / Withdrawal columns: --in-col Deposit --out-col Withdrawal
> Output: Excel "Reconciliation", "Book only", "Bank only", "Matched".
> 
> Example
>     python bank_reconciliation.py --book cashbook_dec.xlsx --bank stmt_dec.xlsx         --bank-balance 11300.73 --book-balance 13850.00 --as-at 2026-12-31
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--book`，必須）
- 收款正數、付款負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Description | 必填 | `--desc-col` |
| Amount | 必填 | `--amt-col` |
| Ref | 可選 | `--ref-col` |

**2. 第一張工作表（名稱任意）**（參數 `--bank`，必須）
- 用收入／支出兩欄就填 --in-col、--out-col，唔使 Amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Description | 必填 | `--desc-col` |
| Amount | 必填 | `--amt-col` |
| Ref | 可選 | `--ref-col` |
| （你用 --in-col 填嘅欄名） | 可選 | `--in-col` |
| （你用 --out-col 填嘅欄名） | 可選 | `--out-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `matched.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `rec_df.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--book` | `-` | - |
| `--bank` | `-` | - |
| `--book-balance` | `-` | cash book balance at the date |
| `--bank-balance` | `-` | bank statement closing balance |
| `--as-at` | `-` | - |
| `--date-col` | `Date` | - |
| `--desc-col` | `Description` | - |
| `--amt-col` | `Amount` | - |
| `--ref-col` | `Ref` | - |
| `--in-col` | `-` | - |
| `--out-col` | `-` | - |
| `--days` | `5` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Bank_Reconciliation.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 39 行）
- 函式 `def prepare(df, a, label)`（第 46 行）
- 函式 `def match(book, bank, days)`（第 63 行）
- 函式 `def main()`（第 88 行）

## 執行方式
```powershell
python store/excel/bank_reconciliation.py --book <值> --bank <值>
```

---

## 批量清理空格、全形字元與文字數字

- **檔案路徑**：`store/excel/clean_text_numbers.py`
- **分類**：📊 Excel / 對數
- **規模**：107 行 · 4438 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
移除不可見空白、`Chr(160)` 及將文字數字轉回 float。

> **程式碼內註解（Docstring）**：
> Clean messy exported data: spaces, CHAR(160), full-width characters, text numbers (covers py_xl_05).
> 
> For every text cell (all sheets, or --sheets):
>   * removes non-breaking spaces (CHAR(160)), zero-width spaces, tabs, line
>     breaks, leading / trailing spaces, and squeezes double spaces
>   * converts full-width characters to normal ones: ＡＢＣ１２３，．（） -> ABC123,.()
>     (Chinese characters are not touched)
> For columns you list in --num-cols (or every column with --all-numeric):
>   * text numbers become real numbers: "1,234.50" -> 1234.5, "(1,234.50)" -> -1234.5,
>     "1,234.50-" -> -1234.5, "HK$1,234" -> 1234, "12%" -> 0.12
>   * text that keeps a leading zero (e.g. account 00123) is left as text
> Writes <name>_clean.xlsx and prints what was changed per sheet.
> Formulas are not touched.
> 
> Example
>     python clean_text_numbers.py --input erp_export.xlsx --num-cols "Amount,Debit,Credit"
>     python clean_text_numbers.py --input dump.xlsx --all-numeric
> 
> Dependencies: pandas, openpyxl  (openpyxl edits the cells in place so formats stay)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 任何工作表；可以用 --sheets 揀；要轉數字嘅欄名用 --num-cols 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `unicodedata`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheets` | `-` | - |
| `--header-row` | `1` | - |
| `--num-cols` | `-` | headers of columns to convert to numbers |
| `--all-numeric` | `-` | try every column |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 34 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def clean_text(s)`（第 39 行）
- 函式 `def to_number(s)`（第 47 行）
- 函式 `def main()`（第 64 行）

## 執行方式
```powershell
python store/excel/clean_text_numbers.py --input <值> --sheets <值>
```

---

## 兩份 Excel 欄位結構與數值差異比較

- **檔案路徑**：`store/excel/compare_workbooks.py`
- **分類**：📊 Excel / 對數
- **規模**：135 行 · 5927 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊版本報表，精準標記新增/刪除列與改動儲存格。

> **程式碼內註解（Docstring）**：
> Compare two versions of a report: columns, rows and changed cells (covers py_xl_04).
> 
> Two modes
>   * --key "Invoice"  (recommended): rows are matched by a key column (or
>     several: --key "Entity,Invoice"), so inserted / deleted / re-sorted
>     rows do not cause false differences.
>   * no --key: rows are compared by position (row 1 vs row 1 ...).
> Reports
>   "Summary"       column changes, row counts
>   "Added rows"    rows only in NEW
>   "Deleted rows"  rows only in OLD
>   "Changed cells" key, column, old value, new value, difference
>   "NEW marked"    the NEW sheet with changed cells yellow, added rows green
> Numbers equal within --tol are treated as equal.
> 
> Example
>     python compare_workbooks.py --old ar_v1.xlsx --new ar_v2.xlsx --key Invoice
>     python compare_workbooks.py --old tb_nov.xlsx --new tb_dec.xlsx --sheet TB --key Account --tol 0.01
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--old`，必須）
- 工作表用 --old-sheet 揀；填咗 --key 會按鍵值配對，唔填就逐行比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 可選 | `--key` |

**2. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--new`，必須）
- 工作表用 --new-sheet 揀；欄名要同舊檔一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --key 填嘅欄名） | 可選 | `--key` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `ch.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | - |
| `--new` | `-` | - |
| `--sheet` | `-` | sheet name in both files (default first) |
| `--old-sheet` | `-` | - |
| `--new-sheet` | `-` | - |
| `--key` | `-` | key column(s), comma separated |
| `--tol` | `1e-06` | - |
| `--out` | `Compare_Result.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def same(a, b, tol)`（第 39 行）
- 函式 `def main()`（第 48 行）

## 執行方式
```powershell
python store/excel/compare_workbooks.py --old <值> --new <值>
```

---

## 跨月份歷史交易 SQL 快速對數

- **檔案路徑**：`store/excel/cross_month_recon.py`
- **分類**：📊 Excel / 對數
- **規模**：122 行 · 5545 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 SQL 視窗函數快速搵出跨月未配對或重複入帳紀錄。

> **程式碼內註解（Docstring）**：
> Cross-month transaction checks with SQL window functions (covers py_db_04).
> 
> Finds, across many months of postings:
>   1. DUPLICATES   - the same party + reference + amount posted more than
>                     once (often in two different months)
>   2. NOT CLEARED  - references whose postings do not net to zero, e.g. an
>                     invoice never paid, an accrual never reversed, a
>                     suspense item left open; shows months open and the
>                     running balance by month (LAG / SUM OVER)
>   3. LATE CLEARED - references that net to zero but only after
>                     more than --max-months months
> Input : either a table in a SQLite DB (--db + --table) or an Excel/CSV file
>         (loaded into an in-memory SQLite DB). Columns (rename with options):
>           Date, Party, Ref, Amount   (Amount signed: Dr +, Cr -)
> Output: Excel with sheets Duplicates, Not cleared, Late cleared, Monthly
>         running balance; the SQL used is shown at the top of the script.
> Needs SQLite 3.25+ for window functions (Python 3.8+ ships with it).
> 
> Example
>     python cross_month_recon.py --input suspense_2026.xlsx
>     python cross_month_recon.py --db gl.db --table gl --ref-col invoice_no --party-col customer
> 
> Dependencies: sqlite3, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 借方正數、貸方負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Party | 必填 | `--party-col` |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**2. 唔係工作表**（參數 `--db`，同其他來源揀一樣）
- 改用資料庫時：SQLite 檔，資料表用 --table 指定，欄位同上

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `dup.to_excel()` 輸出報表或檔案
- `late.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `run.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | Excel/CSV file |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--date-col` | `Date` | - |
| `--party-col` | `Party` | - |
| `--ref-col` | `Ref` | - |
| `--amt-col` | `Amount` | - |
| `--max-months` | `2` | - |
| `--out` | `Cross_Month_Recon.xlsx` | - |

## 程式結構
- 函式 `def month_diff(a, b)`（第 60 行）
- 函式 `def main()`（第 66 行）

## 執行方式
```powershell
python store/excel/cross_month_recon.py --input <值> --db <值>
```

---

## 上線切換清單關鍵路徑計算

- **檔案路徑**：`store/excel/cutover_critical_path.py`
- **分類**：📊 Excel / 對數
- **規模**：258 行 · 12004 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由任務時間同前置任務計算最早完成時間同關鍵路徑，標示延誤會影響上線嘅工作。

> **程式碼內註解（Docstring）**：
> 上線切換清單關鍵路徑計算 (covers n300_py_115)
> 
> 由任務時間同前置任務計算最早完成時間同關鍵路徑，標示延誤會影響上線嘅工作。
> 
> Input :
>     --tasks      任務表，欄位：Task ID、Hours、Depends On（多個用 ; 分隔），可加 Task、Owner（必填）
>     --start      開始時間，例如 2026-01-31T18:00（必填）
>     --deadline   最遲上線時間，例如 2026-02-01T08:00
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Cutover_Path.xlsx，工作表：Schedule（每項最早最遲時間同緩衝）、Critical Path
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python cutover_critical_path.py --tasks tasks.xlsx --start start
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tasks`，必須）
- 任務表，欄位：Task ID、Hours、Depends On（多個用 ; 分隔），可加 Task、Owner

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Task ID | 必填 | - |
| Hours | 必填 | 時數、工時 |
| Depends On | 必填 | - |
| Task | 可選 | - |
| Owner | 可選 | 負責人、Assignee |

**唔同名點算**：欄名唔同：填 --map，例如 Task ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `graphlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tasks` | `-` | 任務表，欄位：Task ID、Hours、Depends On（多個用 ; 分隔），可加 Task、Owner（必填） |
| `--start` | `-` | 開始時間，例如 2026-01-31T18:00（必填） |
| `--deadline` | `-` | 最遲上線時間，例如 2026-02-01T08:00 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 101 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 116 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 121 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 133 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 173 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 179 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 184 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 198 行）
- 函式 `def main()`（第 240 行）

## 執行方式
```powershell
python store/excel/cutover_critical_path.py --tasks <值> --start <值>
```

---

## 敏感資料匿名化工具 (Data Masking)

- **檔案路徑**：`store/excel/data_masking.py`
- **分類**：📊 Excel / 對數
- **規模**：172 行 · 8156 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動將真實公司名、電話、戶口轉成代號，方便安全交俾 AI 分析。

> **程式碼內註解（Docstring）**：
> 敏感資料匿名化工具 Data Masking (covers py2_xl_03)
> 
> Replaces real names, phone numbers, account numbers and e-mails with codes,
> so a file can be shared or given to an AI tool. The same real value always
> gets the same code, across every sheet and every run that uses the same key file.
> 
> Input : --input Excel/CSV and one or more rules  --mask "Column=type"
>           name     -> Client_001, Client_002 ... (prefix with --prefix "Column=Vendor")
>           company  -> same as name, prefix "Company"
>           phone    -> 9XXX-XX12 style: only the last 2 digits kept
>           account  -> ****-***-123: only the last 3 digits kept
>           email    -> user_001@example.com
>           id       -> ID_001 (HKID, staff ID ...)
>           drop     -> column emptied
>         --text-cols "Description,Remarks": real values found inside these
>         free-text columns (from the masked name/company columns) are replaced too.
>         --key masking_key.xlsx: mapping file to reuse (and update) between runs.
> Output: <name>_masked.xlsx (all sheets for Excel input) and the key file.
>         KEEP THE KEY FILE PRIVATE: it turns the codes back into real values.
>         Do not send it together with the masked file.
> 
> Example
>     python data_masking.py --input ar_ledger.xlsx --mask "Customer=name" --mask "Phone=phone" --mask "Bank A/C=account"
>     python data_masking.py --input ap.xlsx --mask "Vendor=company" --prefix "Vendor=Vendor" --text-cols Description --key ap_key.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 要遮蓋嘅欄用 --mask 指定，例如 Customer=name;Phone=phone

**2. 唔係工作表**（參數 `--key`，可選）
- 對照表檔案，第一次執行會自動建立

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--mask` | `-` | "Column=name|company|phone|account|email|id|drop" |
| `--prefix` | `-` | "Column=Prefix" |
| `--text-cols` | `-` | - |
| `--key` | `masking_key.xlsx` | - |
| `--out` | `-` | - |

## 程式結構
- 類別 `class Masker`（第 89 行）— 方法：`__init__()`, `code()`, `apply()`
- 函式 `def default_out(src, name)`（第 36 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 41 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 69 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 80 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 126 行）

## 執行方式
```powershell
python store/excel/data_masking.py --input <值> --mask <值>
```

---

## 缺陷帳齡與 SLA 逾期報告

- **檔案路徑**：`store/excel/defect_aging_sla.py`
- **分類**：📊 Excel / 對數
- **規模**：224 行 · 11185 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按嚴重程度計算由開單至今工作日，標示超出回應同修復時限嘅缺陷。

> **程式碼內註解（Docstring）**：
> 缺陷帳齡與 SLA 逾期報告 (covers n300_py_048)
> 
> 按嚴重程度計算由開單至今工作日，標示超出回應同修復時限嘅缺陷。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Severity、Status、Created，可加 Closed、Owner、Title（必填）
>     --sla        各級修復工作日上限（預設 Critical=1;High=3;Medium=10;Low=20）
>     --closed     當作已完成嘅狀態（預設 Closed;Done;關閉;已關閉）
>     --asof       計至邊日（留空就係今日）
>     --holidays   公眾假期表，欄位：Date
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Aging.xlsx，工作表：Overdue、All、Summary；按工作日計，唔計開單當日
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_aging_sla.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Severity、Status、Created，可加 Closed、Owner、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |
| Created | 必填 | 開單日期、Created Date |
| Closed | 可選 | 關閉日期、Closed Date |
| Owner | 可選 | 負責人、Assignee |
| Title | 可選 | 標題、名稱、Summary |

**2. 第一張工作表（名稱任意）**（參數 `--holidays`，可選）
- 公眾假期表，欄位：Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status、Created，可加 Closed、Owner、Title（必填） |
| `--sla` | `Critical=1;High=3;Medium=10;Low=20` | 各級修復工作日上限 |
| `--closed` | `Closed;Done;關閉;已關閉` | 當作已完成嘅狀態 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--holidays` | `-` | 公眾假期表，欄位：Date |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 102 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 115 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 120 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 132 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def workdays(start, end, holidays)`（第 172 行） — start 之後至 end（包括 end）有幾多個工作日。
- 函式 `def run(a)`（第 181 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/excel/defect_aging_sla.py --defects <值> --sla <值>
```

---

## 缺陷預計關閉日期推算

- **檔案路徑**：`store/excel/defect_close_forecast.py`
- **分類**：📊 Excel / 對數
- **規模**：210 行 · 10222 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按近幾日平均關閉速度推算餘下缺陷完成日期，並列出樂觀、正常同保守三個情況。

> **程式碼內註解（Docstring）**：
> 缺陷預計關閉日期推算 (covers n300_py_058)
> 
> 按近幾日平均關閉速度推算餘下缺陷完成日期，並列出樂觀、正常同保守三個情況。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Created、Closed（必填）
>     --days       用最近幾多個工作日計速度（預設 10）
>     --asof       計至邊日（留空就係今日）
>     --target     目標完成日，會計出每日要關幾多張
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Forecast.xlsx，有樂觀、正常、保守三個情況
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_close_forecast.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Created、Closed

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Created | 必填 | 開單日期、Created Date |
| Closed | 必填 | 關閉日期、Closed Date |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Created、Closed（必填） |
| `--days` | `10` | 用最近幾多個工作日計速度 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--target` | `-` | 目標完成日，會計出每日要關幾多張 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 102 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/defect_close_forecast.py --defects <值> --days <值>
```

---

## 每日缺陷趨勢與未關閉曲線

- **檔案路徑**：`store/excel/defect_daily_trend.py`
- **分類**：📊 Excel / 對數
- **規模**：217 行 · 10198 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按日計算新開、關閉同未關閉數量，輸出 Excel 圖表並分開嚴重程度。

> **程式碼內註解（Docstring）**：
> 每日缺陷趨勢與未關閉曲線 (covers n300_py_052)
> 
> 按日計算新開、關閉同未關閉數量，輸出 Excel 圖表並分開嚴重程度。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Created、Closed，可加 Severity（必填）
>     --to         計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Trend.xlsx，有每日新開、關閉、未關閉數量同折線圖
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_daily_trend.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Created、Closed，可加 Severity

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Created | 必填 | 開單日期、Created Date |
| Closed | 必填 | 關閉日期、Closed Date |
| Severity | 可選 | 嚴重程度 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Created、Closed，可加 Severity（必填） |
| `--to` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def day(series)`（第 104 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 117 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 129 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 169 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/excel/defect_daily_trend.py --defects <值> --to <值>
```

---

## 重複缺陷偵測

- **檔案路徑**：`store/excel/defect_duplicates.py`
- **分類**：📊 Excel / 對數
- **規模**：195 行 · 9498 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用標題、模組同錯誤訊息計相似度，列出可能重複嘅缺陷配對供負責人確認。

> **程式碼內註解（Docstring）**：
> 重複缺陷偵測 (covers n300_py_047)
> 
> 用標題、模組同錯誤訊息計相似度，列出可能重複嘅缺陷配對供負責人確認。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title，可加 Description、Module、Status（必填）
>     --threshold  相似度門檻，0 至 1（預設 0.7）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Duplicates.xlsx，列出疑似重複配對，唔會自動合併
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_duplicates.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title，可加 Description、Module、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Description | 可選 | 描述、內容、說明 |
| Module | 可選 | 模組、功能模組 |
| Status | 可選 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `itertools`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title，可加 Description、Module、Status（必填） |
| `--threshold` | `0.7` | 相似度門檻，0 至 1 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 100 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 112 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 152 行）
- 函式 `def main()`（第 178 行）

## 執行方式
```powershell
python store/excel/defect_duplicates.py --defects <值> --threshold <值>
```

---

## 缺陷熱點矩陣報告

- **檔案路徑**：`store/excel/defect_heatmap.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 10148 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將模組對嚴重程度整成矩陣並加色階，標示缺陷密度最高嘅位置。

> **程式碼內註解（Docstring）**：
> 缺陷熱點矩陣報告 (covers n300_py_057)
> 
> 將模組對嚴重程度整成矩陣並加色階，標示缺陷密度最高嘅位置。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Module、Severity，可加 Status（必填）
>     --open-only  只計未關閉
>     --closed     當作已關閉（預設 Closed;Done;關閉;已關閉）
>     --weights    各級權重（預設 Critical=10;High=5;Medium=2;Low=1）
>     --cases      個案表，欄位：Case ID、Module（有就計每 100 個個案幾多缺陷）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Heatmap.xlsx，模組對嚴重程度矩陣，附加權分數同色階
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_heatmap.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Module、Severity，可加 Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Module | 必填 | 模組、功能模組 |
| Severity | 必填 | 嚴重程度 |
| Status | 可選 | 狀態 |

**2. 第一張工作表（名稱任意）**（參數 `--cases`，可選）
- 個案表，欄位：Case ID、Module（有就計每 100 個個案幾多缺陷）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 必填 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Module、Severity，可加 Status（必填） |
| `--open-only` | `-` | 只計未關閉 |
| `--closed` | `Closed;Done;關閉;已關閉` | 當作已關閉 |
| `--weights` | `Critical=10;High=5;Medium=2;Low=1` | 各級權重 |
| `--cases` | `-` | 個案表，欄位：Case ID、Module（有就計每 100 個個案幾多缺陷） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def many(v)`（第 106 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 111 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 123 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 163 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/defect_heatmap.py --defects <值> --open-only <值>
```

---

## 失敗個案未開缺陷檢查

- **檔案路徑**：`store/excel/defect_missing_for_fails.py`
- **分類**：📊 Excel / 對數
- **規模**：202 行 · 9949 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對失敗個案同缺陷編號，列出未開單、編號不存在或者缺陷已關但個案未重測嘅項目。

> **程式碼內註解（Docstring）**：
> 失敗個案未開缺陷檢查 (covers n300_py_051)
> 
> 比對失敗個案同缺陷編號，列出未開單、編號不存在或者缺陷已關但個案未重測嘅項目。
> 
> Input :
>     --cases      執行表，欄位：Case ID、Result、Defect ID，可加 Tester、Module（必填）
>     --defects    缺陷表，欄位：Defect ID、Status（必填）
>     --failed     當作失敗（預設 Fail;Failed;失敗）
>     --closed     當作已關閉（預設 Closed;Done;關閉;已關閉）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Case_Gaps.xlsx，列出未開單、編號唔存在同缺陷已關但未重測
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_missing_for_fails.py --cases cases.xlsx --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 執行表，欄位：Case ID、Result、Defect ID，可加 Tester、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Tester | 可選 | 測試員、Tested By |
| Module | 可選 | 模組、功能模組 |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 執行表，欄位：Case ID、Result、Defect ID，可加 Tester、Module（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Status（必填） |
| `--failed` | `Fail;Failed;失敗` | 當作失敗 |
| `--closed` | `Closed;Done;關閉;已關閉` | 當作已關閉 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def many(v)`（第 104 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 183 行）

## 執行方式
```powershell
python store/excel/defect_missing_for_fails.py --cases <值> --defects <值>
```

---

## 缺陷描述完整度評分

- **檔案路徑**：`store/excel/defect_quality_score.py`
- **分類**：📊 Excel / 對數
- **規模**：183 行 · 9534 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查有冇重現步驟、預期、實際、環境同證據，為每張單評分並列出要補嘅資料。

> **程式碼內註解（Docstring）**：
> 缺陷描述完整度評分 (covers n300_py_056)
> 
> 檢查有冇重現步驟、預期、實際、環境同證據，為每張單評分並列出要補嘅資料。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter（必填）
>     --pass       合格分數（預設 70）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Quality.xlsx，工作表：Score（列明欠缺資料）、By Reporter
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_quality_score.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Description | 必填 | 描述、內容、說明 |
| Steps | 可選 | 步驟、測試步驟 |
| Expected | 可選 | 預期結果、Expected Result |
| Actual | 可選 | 實際結果、Actual Result |
| Environment | 可選 | - |
| Evidence | 可選 | - |
| Severity | 可選 | 嚴重程度 |
| Reporter | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter（必填） |
| `--pass` | `70` | 合格分數 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 98 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 110 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 150 行）
- 函式 `def main()`（第 166 行）

## 執行方式
```powershell
python store/excel/defect_quality_score.py --defects <值> --pass <值>
```

---

## 缺陷重開率分析

- **檔案路徑**：`store/excel/defect_reopen_rate.py`
- **分類**：📊 Excel / 對數
- **規模**：225 行 · 10746 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由狀態歷史計算每個模組同修復版本嘅重開次數，搵出修復質素較弱位置。

> **程式碼內註解（Docstring）**：
> 缺陷重開率分析 (covers n300_py_049)
> 
> 由狀態歷史計算每個模組同修復版本嘅重開次數，搵出修復質素較弱位置。
> 
> Input :
>     --history    狀態歷史表，欄位：Defect ID、Status、Date，可加 Module、Version（必填）
>     --reopened   重開狀態名稱（預設 Reopened;重開）
>     --fixed      視為修好嘅狀態（預設 Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Reopen.xlsx，工作表：Defects、By Module、By Version
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_reopen_rate.py --history history.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--history`，必須）
- 狀態歷史表，欄位：Defect ID、Status、Date，可加 Module、Version

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Date | 必填 | 日期 |
| Module | 可選 | 模組、功能模組 |
| Version | 可選 | 版本 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--history` | `-` | 狀態歷史表，欄位：Defect ID、Status、Date，可加 Module、Version（必填） |
| `--reopened` | `Reopened;重開` | 重開狀態名稱 |
| `--fixed` | `Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉` | 視為修好嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 207 行）

## 執行方式
```powershell
python store/excel/defect_reopen_rate.py --history <值> --reopened <值>
```

---

## 缺陷重測清單按版本產生

- **檔案路徑**：`store/excel/defect_retest_list.py`
- **分類**：📊 Excel / 對數
- **規模**：213 行 · 10604 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入新版本修復編號，產生要重測嘅缺陷、相關個案、原測試員同建議次序。

> **程式碼內註解（Docstring）**：
> 缺陷重測清單按版本產生 (covers n300_py_054)
> 
> 輸入新版本修復編號，產生要重測嘅缺陷、相關個案、原測試員同建議次序。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Version、Status、Severity，可加 Case ID、Title（必填）
>     --version    今次交付版本（必填）
>     --cases      個案表，欄位：Case ID，可加 Tester、Title、Module、Hours
>     --ready      可以重測嘅狀態（預設 Ready-for-Retest;Resolved;Fixed;待重測;已修復）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Retest_List.xlsx，工作表：Retest、Not Ready（寫咗呢個版本但狀態未到）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_retest_list.py --defects defects.xlsx --version version
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Version、Status、Severity，可加 Case ID、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Version | 必填 | 版本 |
| Status | 必填 | 狀態 |
| Severity | 必填 | 嚴重程度 |
| Case ID | 可選 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Title | 可選 | 標題、名稱、Summary |

**2. 第一張工作表（名稱任意）**（參數 `--cases`，可選）
- 個案表，欄位：Case ID，可加 Tester、Title、Module、Hours

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Tester | 可選 | 測試員、Tested By |
| Title | 可選 | 標題、名稱、Summary |
| Module | 可選 | 模組、功能模組 |
| Hours | 可選 | 時數、工時 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Version、Status、Severity，可加 Case ID、Title（必填） |
| `--version` | `-` | 今次交付版本（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID，可加 Tester、Title、Module、Hours |
| `--ready` | `Ready-for-Retest;Resolved;Fixed;待重測;已修復` | 可以重測嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 115 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 120 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 132 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 172 行）
- 函式 `def main()`（第 194 行）

## 執行方式
```powershell
python store/excel/defect_retest_list.py --defects <值> --version <值>
```

---

## 缺陷根本原因分類建議

- **檔案路徑**：`store/excel/defect_root_cause.py`
- **分類**：📊 Excel / 對數
- **規模**：196 行 · 10276 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用可修改關鍵字規則建議需求、設定、程式、資料或環境原因，保留人手確認欄。

> **程式碼內註解（Docstring）**：
> 缺陷根本原因分類建議 (covers n300_py_053)
> 
> 用可修改關鍵字規則建議需求、設定、程式、資料或環境原因，保留人手確認欄。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title，可加 Description、Resolution（必填）
>     --rules      關鍵字規則表，欄位：Cause、Keywords（留空就用內置規則）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Root_Cause.xlsx，建議原因加信心，留有人手確認欄
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_root_cause.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title，可加 Description、Resolution

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Description | 可選 | 描述、內容、說明 |
| Resolution | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--rules`，可選）
- 關鍵字規則表，欄位：Cause、Keywords（留空就用內置規則）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Cause | 必填 | - |
| Keywords | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title，可加 Description、Resolution（必填） |
| `--rules` | `-` | 關鍵字規則表，欄位：Cause、Keywords（留空就用內置規則） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 99 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 104 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 116 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 156 行）
- 函式 `def main()`（第 179 行）

## 執行方式
```powershell
python store/excel/defect_root_cause.py --defects <值> --rules <值>
```

---

## 缺陷清單匯出檔標準化

- **檔案路徑**：`store/excel/defect_standardize.py`
- **分類**：📊 Excel / 對數
- **規模**：216 行 · 11429 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 Jira、Azure DevOps 或自製清單嘅不同欄名統一為標準欄位，並列出未能對應嘅值。

> **程式碼內註解（Docstring）**：
> 缺陷清單匯出檔標準化 (covers n300_py_046)
> 
> 將 Jira、Azure DevOps 或自製清單嘅不同欄名統一為標準欄位，並列出未能對應嘅值。
> 
> Input :
>     --defects    缺陷清單匯出檔（Jira、Azure DevOps 或自製）（必填）
>     --source     來源名稱，會寫入 Source 欄
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defects_Standard.xlsx，工作表：Defects（統一欄名同狀態）、Check（未能對應嘅值）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_standardize.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 任何缺陷匯出檔；常見欄名會自動對照，認唔到就用 --map

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 可選 | 缺陷編號、Bug ID、Issue Key |
| Title | 可選 | 標題、名稱、Summary |
| Status | 可選 | 狀態 |
| Severity | 可選 | 嚴重程度 |
| Priority | 可選 | 優先級、優先次序 |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷清單匯出檔（Jira、Azure DevOps 或自製）（必填） |
| `--source` | `-` | 來源名稱，會寫入 Source 欄 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def day(series)`（第 103 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 116 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 128 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 168 行）
- 函式 `def main()`（第 199 行）

## 執行方式
```powershell
python store/excel/defect_standardize.py --defects <值> --source <值>
```

---

## 缺陷狀態跳步檢查

- **檔案路徑**：`store/excel/defect_status_jumps.py`
- **分類**：📊 Excel / 對數
- **規模**：219 行 · 10753 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按允許狀態流程核對歷史紀錄，列出未重測就關閉或者冇修復版本嘅缺陷。

> **程式碼內註解（Docstring）**：
> 缺陷狀態跳步檢查 (covers n300_py_050)
> 
> 按允許狀態流程核對歷史紀錄，列出未重測就關閉或者冇修復版本嘅缺陷。
> 
> Input :
>     --history    狀態歷史表，欄位：Defect ID、Status、Date，可加 Version、User（必填）
>     --flow       允許流程表，欄位：From、To（留空就用標準流程）
>     --retest     關閉前必須出現嘅狀態（留 none 代表唔檢查）（預設 Retest-Passed;重測通過）
>     --closed     關閉狀態名稱（預設 Closed;關閉）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Status_Check.xlsx，列出跳步、未重測就關閉同冇修復版本
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_status_jumps.py --history history.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--history`，必須）
- 狀態歷史表，欄位：Defect ID、Status、Date，可加 Version、User

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Date | 必填 | 日期 |
| Version | 可選 | 版本 |
| User | 可選 | 用戶、使用者 |

**2. 第一張工作表（名稱任意）**（參數 `--flow`，可選）
- 允許流程表，欄位：From、To（留空就用標準流程）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From | 必填 | - |
| To | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--history` | `-` | 狀態歷史表，欄位：Defect ID、Status、Date，可加 Version、User（必填） |
| `--flow` | `-` | 允許流程表，欄位：From、To（留空就用標準流程） |
| `--retest` | `Retest-Passed;重測通過` | 關閉前必須出現嘅狀態（留 none 代表唔檢查） |
| `--closed` | `Closed;關閉` | 關閉狀態名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/excel/defect_status_jumps.py --history <值> --flow <值>
```

---

## 供應商缺陷回覆檔對照更新

- **檔案路徑**：`store/excel/defect_vendor_reply.py`
- **分類**：📊 Excel / 對數
- **規模**：203 行 · 9967 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取供應商交回 Excel，按編號比較狀態同備註，產生待更新清單並標示雙方唔一致項目。

> **程式碼內註解（Docstring）**：
> 供應商缺陷回覆檔對照更新 (covers n300_py_060)
> 
> 讀取供應商交回 Excel，按編號比較狀態同備註，產生待更新清單並標示雙方唔一致項目。
> 
> Input :
>     --master     我方缺陷表，欄位：Defect ID、Status，可加 Remark（必填）
>     --reply      供應商回覆檔，欄位：Defect ID、Status，可加 Remark（必填）
>     --compare    另外要比較嘅欄位，用 ; 分隔，例如 Version;Due Date
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Vendor_Reply_Check.xlsx，工作表：Differences、Vendor Only、No Reply；唔會改動主表
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_vendor_reply.py --master master.xlsx --reply reply.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）
- --compare 填咗嘅欄都要有

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Remark | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--reply`，必須）
- --compare 填咗嘅欄都要有

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Remark | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--master` | `-` | 我方缺陷表，欄位：Defect ID、Status，可加 Remark（必填） |
| `--reply` | `-` | 供應商回覆檔，欄位：Defect ID、Status，可加 Remark（必填） |
| `--compare` | `-` | 另外要比較嘅欄位，用 ; 分隔，例如 Version;Due Date |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def many(v)`（第 103 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 108 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 120 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 160 行）
- 函式 `def main()`（第 185 行）

## 執行方式
```powershell
python store/excel/defect_vendor_reply.py --master <值> --reply <值>
```

---

## Excel 批量加上/更新自動欄寬與凍結標題

- **檔案路徑**：`store/excel/excel_autofit_freeze.py`
- **分類**：📊 Excel / 對數
- **規模**：136 行 · 5361 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一次過幫資料夾入面所有報表自動調好欄寬唔會出現 `###`。

> **程式碼內註解（Docstring）**：
> Excel 批量加上/更新自動欄寬與凍結標題 (covers py2_xl_01)
> 
> Input : --folder of .xlsx files (or --file one file). For every sheet:
>           * column width fitted to the longest shown value (numbers measured
>             with their number format, e.g. 1,234,567.89), so no "#####"
>           * the header row frozen: the first row that has text in most of its
>             used cells (within the first 10 rows), or --header-row N
>           * header row bold, AutoFilter on the header (--no-filter to skip)
>         --max-width caps very long text columns (default 60).
> Output: copies in --out-dir (default "formatted"); with --inplace the files are
>         changed where they are after a .bak copy is made. Files with macros
>         (.xlsm) are skipped: open those in Excel instead.
>         Note: openpyxl keeps cell values, formats and formulas, but charts and
>         pictures in the file may be lost, so files with charts are skipped
>         unless you add --force.
> 
> Example
>     python excel_autofit_freeze.py --folder month_end_reports
>     python excel_autofit_freeze.py --file tb.xlsx --header-row 3 --inplace
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 複製 / 歸檔檔案

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾，工作表名同欄位不限

**2. 全部工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）
- 任何工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `shutil.copy2()` 複製檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `shutil`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--header-row` | `-` | - |
| `--max-width` | `60` | - |
| `--no-filter` | `-` | - |
| `--inplace` | `-` | - |
| `--force` | `-` | also process files with charts or pictures |
| `--out-dir` | `formatted` | - |

## 程式結構
- 函式 `def shown(v, fmt)`（第 35 行）
- 函式 `def width_of(s)`（第 54 行）
- 函式 `def header_row(ws)`（第 58 行）
- 函式 `def has_drawings(path)`（第 68 行）
- 函式 `def process(path, dest, a)`（第 73 行）
- 函式 `def main()`（第 98 行）

## 執行方式
```powershell
python store/excel/excel_autofit_freeze.py --folder <值> --file <值>
```

---

## Excel 批次填表機（一列資料一份表）

- **檔案路徑**：`store/excel/excel_batch_fill.py`
- **分類**：📊 Excel / 對數
- **規模**：202 行 · 9058 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取名單同欄位位置對照表，將每列填入指定 Excel 範本並按編號另存。

> **程式碼內註解（Docstring）**：
> Excel 批次填表機（一列資料一份表） (covers n300_py_132)
> 
> 讀取名單同欄位位置對照表，將每列填入指定 Excel 範本並按編號另存。
> 
> Input :
>     --data       資料表，每列填一份表（必填）
>     --template   Excel 範本檔（xlsx / xlsm）（必填）
>     --cells      位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填）
>     --name-col   用邊一欄做檔名（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Filled_Forms 資料夾，每列一份；保留範本格式同公式
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_batch_fill.py --data data.xlsx --template template.xlsx --cells cells.xlsx --name-col name-col.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 每列填一份；其他欄名要同位置對照表嘅 Field 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --name-col 填嘅欄名） | 必填 | `--name-col` |

**2. 唔係工作表**（參數 `--template`，必須）
- Excel 範本；工作表名要同位置對照表嘅 Sheet 一樣（冇填就用第一張）

**3. 第一張工作表（名稱任意）**（參數 `--cells`，必須）
- 位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Cell | 必填 | - |
| Sheet | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 資料表，每列填一份表（必填） |
| `--template` | `-` | Excel 範本檔（xlsx / xlsm）（必填） |
| `--cells` | `-` | 位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填） |
| `--name-col` | `-` | 用邊一欄做檔名（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def to_num(v)`（第 130 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 136 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 141 行）
- 函式 `def main()`（第 183 行）

## 執行方式
```powershell
python store/excel/excel_batch_fill.py --data <值> --template <值>
```

---

## 多份 Excel 指定範圍快照存檔

- **檔案路徑**：`store/excel/excel_cell_snapshot.py`
- **分類**：📊 Excel / 對數
- **規模**：233 行 · 9635 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定抄低多份工作簿嘅重要格仔，每日加一列，方便追蹤數字幾時改變。

> **程式碼內註解（Docstring）**：
> 多份 Excel 指定範圍快照存檔 (covers n300_py_131)
> 
> 按設定抄低多份工作簿嘅重要格仔，每日加一列，方便追蹤數字幾時改變。
> 
> Input :
>     --cells      設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填）
>     --log        累積紀錄檔，每次執行加一列（預設 Cell_Snapshot_Log.xlsx）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     更新累積紀錄檔（工作表 Log），並顯示同上次比較有邊啲數字改變
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_cell_snapshot.py --cells cells.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cells`，必須）
- 設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Label | 必填 | - |
| File | 必填 | - |
| Sheet | 必填 | - |
| Cell | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Label=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cells` | `-` | 設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填） |
| `--log` | `Cell_Snapshot_Log.xlsx` | 累積紀錄檔，每次執行加一列 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def to_num(v)`（第 132 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 138 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 154 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 216 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`tmp.unlink`），請小心使用。

## 執行方式
```powershell
python store/excel/excel_cell_snapshot.py --cells <值> --log <值>
```

---

## Excel 問卷回收彙總與漏填檢查

- **檔案路徑**：`store/excel/excel_form_collect.py`
- **分類**：📊 Excel / 對數
- **規模**：236 行 · 11484 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由多份相同格式問卷抽取答案，合併成總表並列出未交、漏填同答案超出選項。

> **程式碼內註解（Docstring）**：
> Excel 問卷回收彙總與漏填檢查 (covers n300_py_133)
> 
> 由多份相同格式問卷抽取答案，合併成總表並列出未交、漏填同答案超出選項。
> 
> Input :
>     --folder     收返嚟嘅問卷資料夾（xlsx / xlsm）（必填）
>     --spec       題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）（必填）
>     --people     應交名單，欄位：Name（用嚟核對檔名或者姓名題）
>     --name-q     邊條題目係姓名（留空就用檔名）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Form_Results.xlsx，工作表：Answers、Issues、Not Returned、Counts
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_form_collect.py --folder folder --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 問卷 Excel 資料夾；工作表名同儲存格由題目表嘅 Sheet、Cell 決定（冇填 Sheet 就用第一張）

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Question | 必填 | - |
| Cell | 必填 | - |
| Sheet | 可選 | - |
| Required | 可選 | - |
| Options | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--people`，可選）
- 應交名單，欄位：Name（用嚟核對檔名或者姓名題）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |

**唔同名點算**：欄名唔同：填 --map，例如 Question=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 收返嚟嘅問卷資料夾（xlsx / xlsm）（必填） |
| `--spec` | `-` | 題目表，欄位：Question、Cell，可加 Sheet、Required、Options（用 ; 分隔）（必填） |
| `--people` | `-` | 應交名單，欄位：Name（用嚟核對檔名或者姓名題） |
| `--name-q` | `-` | 邊條題目係姓名（留空就用檔名） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 107 行）
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 170 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 217 行）

## 執行方式
```powershell
python store/excel/excel_form_collect.py --folder <值> --spec <值>
```

---

## Excel 同列公式一致性檢查

- **檔案路徑**：`store/excel/excel_formula_consistency.py`
- **分類**：📊 Excel / 對數
- **規模**：170 行 · 7477 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將公式轉成相對位置格式，搵出同一欄入面突然唔同或者被數值覆蓋嘅儲存格。

> **程式碼內註解（Docstring）**：
> Excel 同列公式一致性檢查 (covers n300_py_130)
> 
> 將公式轉成相對位置格式，搵出同一欄入面突然唔同或者被數值覆蓋嘅儲存格。
> 
> Input :
>     --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
>     --min        同一欄最少要有幾多條公式先檢查（預設 4）
> Output:
>     Formula_Consistency.xlsx，列出同一欄入面突然唔同或者被數值覆蓋嘅儲存格；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_formula_consistency.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何有公式嘅 Excel，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Excel 檔（xlsx / xlsm）（必填） |
| `--min` | `4` | 同一欄最少要有幾多條公式先檢查 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def txt(v)`（第 34 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def out_path(out, src, name)`（第 43 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 55 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 95 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 100 行）
- 函式 `def main()`（第 155 行）

## 執行方式
```powershell
python store/excel/excel_formula_consistency.py --file <值> --min <值>
```

---

## Excel 硬編碼數字公式檢查

- **檔案路徑**：`store/excel/excel_hardcoded_numbers.py`
- **分類**：📊 Excel / 對數
- **規模**：156 行 · 7666 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出公式入面直接打入嘅數字，例如稅率或匯率，列出位置供改成參數格。

> **程式碼內註解（Docstring）**：
> Excel 硬編碼數字公式檢查 (covers n300_py_129)
> 
> 搵出公式入面直接打入嘅數字，例如稅率或匯率，列出位置供改成參數格。
> 
> Input :
>     --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
>     --allow      正常會出現嘅數字，用 ; 分隔（預設 0;1;-1;2;12;100;365）
> Output:
>     Hardcoded_Numbers.xlsx，工作表：Findings、By Number；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_hardcoded_numbers.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何有公式嘅 Excel，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Excel 檔（xlsx / xlsm）（必填） |
| `--allow` | `0;1;-1;2;12;100;365` | 正常會出現嘅數字，用 ; 分隔 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def txt(v)`（第 32 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 41 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 46 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 58 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 98 行）
- 函式 `def main()`（第 141 行）

## 執行方式
```powershell
python store/excel/excel_hardcoded_numbers.py --file <值> --allow <值>
```

---

## Excel 隱藏工作表與隱藏資料稽核

- **檔案路徑**：`store/excel/excel_hidden_audit.py`
- **分類**：📊 Excel / 對數
- **規模**：167 行 · 8002 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出隱藏或深度隱藏工作表、隱藏列欄、備註同已命名範圍，對外發送前檢查。

> **程式碼內註解（Docstring）**：
> Excel 隱藏工作表與隱藏資料稽核 (covers n300_py_128)
> 
> 列出隱藏或深度隱藏工作表、隱藏列欄、備註同已命名範圍，對外發送前檢查。
> 
> Input :
>     --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
> Output:
>     Hidden_Audit.xlsx，列出隱藏工作表、列、欄、備註、命名範圍、白色字同外部連結；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_hidden_audit.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何 Excel，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Excel 檔（xlsx / xlsm）（必填） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def out_path(out, src, name)`（第 42 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 54 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 94 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 99 行）
- 函式 `def main()`（第 153 行）

## 執行方式
```powershell
python store/excel/excel_hidden_audit.py --file <值> --out <值>
```

---

## 批量合併 Excel / CSV

- **檔案路徑**：`store/excel/excel_merger.py`
- **分類**：📊 Excel / 對數
- **規模**：49 行 · 1572 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵將 workspace/data_in 入面所有 .xlsx / .csv 檔案合併成一份總表（自動加上來源檔名欄位），輸出到 data_out/merged_result.xlsx。

> **程式碼內註解（Docstring）**：
> 批量合併 Excel / CSV 檔案
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（必須）
- 合併成個 workspace/data_in 嘅 Excel / CSV；每份只讀第一張工作表，欄名一樣先會排埋同一欄

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `merged.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--output` | `merged_result.xlsx` | - |

## 程式結構
- 函式 `def main()`（第 15 行）

## 執行方式
```powershell
python store/excel/excel_merger.py --output <值>
```

---

## Excel / CSV 雙表對數 (Reconciliation)

- **檔案路徑**：`store/excel/excel_reconcile.py`
- **分類**：📊 Excel / 對數
- **規模**：86 行 · 3536 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較兩份 Excel/CSV（例如 Bank Statement 同 GL 明細）嘅金額與編號，自動列出已配對、只喺表 A、只喺表 B、金額唔一致嘅差異報表到 data_out。

> **程式碼內註解（Docstring）**：
> Excel / CSV 雙表對數工具 (Reconciliation)
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file-a`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--key` |
| Amount | 必填 | `--amount` |

**2. 第一張工作表（名稱任意）**（參數 `--file-b`，必須）
- 欄名要同表 A 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--key` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file-a` | `-` | - |
| `--file-b` | `-` | - |
| `--key` | `Ref` | - |
| `--amount` | `Amount` | - |

## 程式結構
- 函式 `def load_table(path)`（第 16 行）
- 函式 `def main()`（第 22 行）

## 執行方式
```powershell
python store/excel/excel_reconcile.py --file-a <值> --file-b <值>
```

---

## Excel 檔案密碼保護與巨集清單

- **檔案路徑**：`store/excel/excel_security_list.py`
- **分類**：📊 Excel / 對數
- **規模**：149 行 · 7508 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料夾，列出每個 Excel 是否加密、含巨集、外部連結或者隱藏工作表。

> **程式碼內註解（Docstring）**：
> Excel 檔案密碼保護與巨集清單 (covers n300_py_127)
> 
> 掃描資料夾，列出每個 Excel 是否加密、含巨集、外部連結或者隱藏工作表。
> 
> Input :
>     --folder     Excel 檔資料夾（必填）
> Output:
>     Excel_Security.xlsx，列出開檔密碼、工作簿保護、巨集、外部連結、隱藏工作表同資料連線；唔會嘗試解除密碼
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python excel_security_list.py --folder folder
> 
> Dependencies: pandas, openpyxl, lxml

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 任何 Excel 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | Excel 檔資料夾（必填） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def files(folder)`（第 32 行）
- 函式 `def out_path(out, src, name)`（第 43 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 55 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 95 行）
- 函式 `def main()`（第 135 行）

## 執行方式
```powershell
python store/excel/excel_security_list.py --folder <值> --out <值>
```

---

## 單一 Excel 檔案瘦身與格式垃圾清理

- **檔案路徑**：`store/excel/excel_slim_cleanup.py`
- **分類**：📊 Excel / 對數
- **規模**：122 行 · 5312 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
移除尾端過多空白格式列，將幾十 MB 肥大表壓回正常大小。

> **程式碼內註解（Docstring）**：
> 單一 Excel 檔案瘦身與格式垃圾清理 (covers py2_xl_10)
> 
> Big file sizes usually come from formatting that runs to row 1,048,576,
> thousands of unused styles, or leftover conditional formats and data
> validations far below the data. This script finds the real last row and column
> with data on every sheet and removes what lies beyond.
> 
> Input : --file book.xlsx. The original is never changed.
>         Files with charts, pictures, pivot tables or macros are refused, because
>         openpyxl (the library used) does not keep those; open them in Excel and
>         use the VBA "trim used range" module instead. --report only measures.
> Output: <name>_slim.xlsx and a report printed and saved as <name>_slim_report.csv:
>         each sheet's used range before and after, row / column formats removed,
>         conditional formats and validations removed or trimmed, file size before
>         and after.
> 
> Example
>     python excel_slim_cleanup.py --file bloated_tb.xlsx
>     python excel_slim_cleanup.py --file bloated_tb.xlsx --report
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何工作表，欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `os`, `pathlib`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--report` | `-` | measure only, do not write a new file |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 36 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def last_data(ws)`（第 41 行）
- 函式 `def main()`（第 50 行）

## 執行方式
```powershell
python store/excel/excel_slim_cleanup.py --file <值> --report <值>
```

---

## Excel 大型檔案轉輕量 Parquet/CSV

- **檔案路徑**：`store/excel/excel_to_csv_parquet.py`
- **分類**：📊 Excel / 對數
- **規模**：100 行 · 4195 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
加速讀取十萬行級報表，減少電腦開啟卡頓。

> **程式碼內註解（Docstring）**：
> Convert big Excel reports to light CSV / Parquet for fast re-use (covers py_xl_07).
> 
> Reading a 100k-row .xlsx takes long every time; reading the same data from
> Parquet or CSV takes a fraction. Convert once, then point your scripts
> (pd.read_parquet / pd.read_csv) at the converted file.
> 
> Input : one .xlsx/.xlsm/.xls file, or --folder (every Excel file in it)
>         all sheets, or --sheet NAME
> Output: next to each file (or in --out-dir):
>           <file>__<sheet>.parquet  (needs pyarrow or fastparquet)
>           <file>__<sheet>.csv      (UTF-8 with BOM, opens cleanly in Excel)
>         --format csv | parquet | both (default: parquet if available, else csv)
>         Prints rows, columns, size before / after and load time.
> Codes like 00123 are read as text (--text-cols "Account,Code") so leading
> zeros are not lost.
> 
> Example
>     python excel_to_csv_parquet.py --input gl_2026.xlsx
>     python excel_to_csv_parquet.py --folder exports --format csv --out-dir light
> 
> Dependencies: pandas (+ optional pyarrow for Parquet; CSV needs nothing else)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 任何工作表；可以用 --sheet 揀一張

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_csv()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--sheet` | `-` | - |
| `--format` | `-` | - |
| `--text-cols` | `-` | columns to keep as text, comma separated |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 33 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def has_parquet()`（第 38 行）
- 函式 `def convert(path, a, fmt)`（第 48 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/excel/excel_to_csv_parquet.py --input <值> --folder <值>
```

---

## Excel 日期時間序列補齊 (填補缺失月份)

- **檔案路徑**：`store/excel/fill_missing_months.py`
- **分類**：📊 Excel / 對數
- **規模**：134 行 · 6875 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動補全斷開嘅日期/月份列並填 0，方便畫連續趨勢圖。

> **程式碼內註解（Docstring）**：
> Excel 日期時間序列補齊 填補缺失月份 (covers py2_xl_09)
> 
> Input : --input Excel/CSV in long format, e.g. Account, Month, Amount.
>         --date-col the date or month column (2026-03, 2026-03-31, Mar-2026 ...)
>         --group-cols columns that identify each series (e.g. "Account,Branch");
>                      leave out for one series
>         --value-cols columns to fill with 0 in the added rows (default: all
>                      numeric columns)
>         --freq M (month, default), Q (quarter), D (day), W (week)
>         --start / --end the range to cover (default: earliest to latest date in
>                      the whole file, so every series covers the same months)
> Output: <name>_filled.xlsx: every series has every period, added rows have the
>         values 0 and "Filled = Yes"; sheet "Wide" has periods as columns (ready
>         for a trend chart); sheet "Added" lists only the rows that were added.
>         Rows with the same group and period are summed first.
> 
> Example
>     python fill_missing_months.py --input expense_by_month.xlsx --date-col Month --group-cols Account
>     python fill_missing_months.py --input sales.csv --date-col Date --group-cols "Shop" --value-cols Sales --start 2026-01 --end 2026-12
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- --group-cols、--value-cols 可以填多欄，用逗號分隔

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --date-col 填嘅欄名） | 必填 | `--date-col` |
| （你用 --group-cols 填嘅欄名） | 可選 | `--group-cols` |
| （你用 --value-cols 填嘅欄名） | 可選 | `--value-cols` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--date-col` | `-` | - |
| `--group-cols` | `-` | - |
| `--value-cols` | `-` | - |
| `--freq` | `M` | - |
| `--start` | `-` | - |
| `--end` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/fill_missing_months.py --input <值> --date-col <值>
```

---

## Excel 多層表頭 (Multi-header) 攤平工具

- **檔案路徑**：`store/excel/flatten_multiheader.py`
- **分類**：📊 Excel / 對數
- **規模**：145 行 · 6827 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將合併兩行標題嘅系統報表還原成標準資料庫單行欄位。

> **程式碼內註解（Docstring）**：
> Excel 多層表頭 Multi-header 攤平工具 (covers py2_xl_07)
> 
> Turns a system report whose headings take two or more rows (often with merged
> cells, e.g. "2026" over "Jan | Feb | Mar") into one heading row per column,
> ready for pivot tables, Power Query or a database.
> 
> Input : --input Excel/CSV, --sheet (default first), --header-rows N (default 2),
>         --skip-rows M (title lines above the headings, default 0),
>         --sep " - " (joins the heading levels: "2026 - Jan"),
>         --fill-down "Region,Branch" (label columns that are filled only on the
>         first line of each group), --drop-total drops rows whose first cell
>         contains "Total" / "合計" / "小計".
> Output: <name>_flat.xlsx with one header row. Headings missing under a merged
>         cell are filled from the left; repeated names get " (2)", " (3)".
>         Fully empty rows and columns are removed.
> 
> Example
>     python flatten_multiheader.py --input sales_by_month.xlsx --header-rows 2
>     python flatten_multiheader.py --input erp_report.xlsx --skip-rows 3 --header-rows 3 --fill-down "Company,Department" --drop-total
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 多層標題報表，欄位不限；標題有幾多列用 --header-rows 填

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--header-rows` | `2` | - |
| `--skip-rows` | `0` | - |
| `--sep` | ` - ` | - |
| `--fill-down` | `-` | - |
| `--drop-total` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/flatten_multiheader.py --input <值> --sheet <值>
```

---

## 自動套用會計專業排版與條件格式

- **檔案路徑**：`store/excel/format_accounting.py`
- **分類**：📊 Excel / 對數
- **規模**：106 行 · 4545 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統一字體、凍結標題、千分位格式、自動欄寬及負數紅字。

> **程式碼內註解（Docstring）**：
> Apply a standard accounting layout to every sheet of a workbook (covers py_xl_03).
> 
> For each worksheet (or --sheets A,B):
>   * one font for the whole sheet (FONT_NAME / FONT_SIZE)
>   * header row bold, light grey fill, bottom border, wrap text, frozen
>   * numeric cells: #,##0.00 with negatives in red brackets, e.g. (1,234.00)
>     (cells already formatted as % or dates are left alone)
>   * date cells: yyyy-mm-dd
>   * conditional format: any negative number in the used range shown red
>   * column widths fitted to content (max MAX_WIDTH)
>   * AutoFilter on the header row
> Saves to a new file (<name>_formatted.xlsx) unless --in-place.
> 
> Example
>     python format_accounting.py --input report.xlsx
>     python format_accounting.py --input report.xlsx --header-row 3 --sheets "P&L,BS" --in-place
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，必須）
- 任何工作表；可以用 --sheets 揀

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheets` | `-` | comma separated sheet names (default all) |
| `--header-row` | `1` | - |
| `--in-place` | `-` | - |
| `--no-filter` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 38 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def main()`（第 43 行）

## 執行方式
```powershell
python store/excel/format_accounting.py --input <值> --sheets <值>
```

---

## Excel 跨工作表公式依賴關係清單

- **檔案路徑**：`store/excel/formula_dependency_map.py`
- **分類**：📊 Excel / 對數
- **規模**：168 行 · 8492 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描所有儲存格公式，列出邊啲表參照緊其他表或外部檔。

> **程式碼內註解（Docstring）**：
> Excel 跨工作表公式依賴關係清單 (covers py2_xl_02)
> 
> Input : --file workbook.xlsx (or .xlsm; macros are not run or changed).
> Output: Excel (--out, default "<name>_dependencies.xlsx") with
>           "Formulas"  every formula that points outside its own sheet: sheet,
>                       cell, formula, sheets it reads, external file it reads
>           "Sheet map" from-sheet x to-sheet: number of formulas linking them
>           "External"  external workbooks referenced ([1], [2] ... resolved to
>                       file names) and how many formulas use each
>           "Names"     defined names and what they point to
>           "Summary"   formula count per sheet, cross-sheet and external counts,
>                       #REF! formulas
>         Read-only: the workbook is not changed.
> 
> Example
>     python formula_dependency_map.py --file group_consol.xlsx
>     python formula_dependency_map.py --file budget.xlsm --out budget_links.xlsx
> 
> Dependencies: openpyxl, re (pandas to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，必須）
- 任何有公式嘅 Excel

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 32 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 37 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 65 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 76 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def external_files(path)`（第 88 行）
- 函式 `def main()`（第 106 行）

## 執行方式
```powershell
python store/excel/formula_dependency_map.py --file <值> --out <值>
```

---

## 智能模糊比對 (Fuzzy Match 供應商名)

- **檔案路徑**：`store/excel/fuzzy_match_names.py`
- **分類**：📊 Excel / 對數
- **規模**：103 行 · 4405 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
配對拼法略有不同嘅公司名稱（如 Ltd vs Limited）。

> **程式碼內註解（Docstring）**：
> Fuzzy-match company / vendor names between two lists (covers py_xl_06).
> 
> Typical use: match bank-statement payer names, or an old vendor list, to
> the vendor master when spelling differs ("ABC Co., Ltd" vs "A.B.C. Company
> Limited").
> Steps
>   1. names are normalised: upper case, punctuation removed, common legal
>      words removed (LIMITED/LTD/CO/COMPANY/HK/HONG KONG/INC/CORP/PLC/LLC),
>      "&" -> AND, full-width -> normal
>   2. exact match on the normalised name first
>   3. otherwise difflib similarity (0-100) against every master name; the
>      best match is taken if score >= --min-score (default 85), and listed
>      as "REVIEW" if between --review-score (default 70) and min-score
> Input : --left file/column (names to match) and --right file/column (master)
> Output: Excel with left name, best master name, score, status
>         (EXACT (normalised) / FUZZY / REVIEW / NO MATCH) and the 2nd best candidate.
> 
> Example
>     python fuzzy_match_names.py --left bank_payers.xlsx --left-col Payer --right vendor_master.xlsx --right-col "Vendor Name"
> 
> Dependencies: pandas, difflib (standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--left`，必須）
- 要配對嘅名單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --left-col 填嘅欄名） | 必填 | `--left-col` |

**2. 第一張工作表（名稱任意）**（參數 `--right`，必須）
- 主檔名單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --right-col 填嘅欄名） | 必填 | `--right-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `out.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `pathlib`, `re`, `unicodedata`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--left` | `-` | - |
| `--left-col` | `-` | - |
| `--right` | `-` | - |
| `--right-col` | `-` | - |
| `--min-score` | `85` | - |
| `--review-score` | `70` | - |
| `--keep-legal-words` | `-` | do not drop LTD, LIMITED, CO ... |
| `--out` | `Fuzzy_Match.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def norm(name, drop_words)`（第 45 行）
- 函式 `def score(a, b)`（第 59 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/excel/fuzzy_match_names.py --left <值> --left-col <值>
```

---

## 上線後首日核對清單產生器

- **檔案路徑**：`store/excel/golive_day1_checklist.py`
- **分類**：📊 Excel / 對數
- **規模**：205 行 · 10675 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按模組產生首日交易、介面、餘額同報表核對表，並附負責人同時間欄。

> **程式碼內註解（Docstring）**：
> 上線後首日核對清單產生器 (covers n300_py_116)
> 
> 按模組產生首日交易、介面、餘額同報表核對表，並附負責人同時間欄。
> 
> Input :
>     --modules    模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）（必填）
>     --date       上線日期（必填）
>     --start      第一項檢查時間（預設 09:00）
>     --interfaces 介面表，欄位：Name，可加 Module、Time
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     GoLive_Day1.xlsx，每個模組有交易、介面、餘額同報表檢查，另有問題記錄表
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python golive_day1_checklist.py --modules modules.xlsx --date date
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--modules`，必須）
- 模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Owner | 可選 | 負責人、Assignee |
| Items | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--interfaces`，可選）
- 介面表，欄位：Name，可加 Module、Time

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Module | 可選 | 模組、功能模組 |
| Time | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Module=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--modules` | `-` | 模組表，欄位：Module，可加 Owner、Items（自訂檢查項目，用 ; 分隔）（必填） |
| `--date` | `-` | 上線日期（必填） |
| `--start` | `09:00` | 第一項檢查時間 |
| `--interfaces` | `-` | 介面表，欄位：Name，可加 Module、Time |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 186 行）

## 執行方式
```powershell
python store/excel/golive_day1_checklist.py --modules <值> --date <值>
```

---

## Intercompany 集團往來對帳表

- **檔案路徑**：`store/excel/ic_recon.py`
- **分類**：📊 Excel / 對數
- **規模**：119 行 · 4866 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動比對兩間關聯公司明細，找出單邊入帳與金額差異。

> **程式碼內註解（Docstring）**：
> Intercompany reconciliation (covers py_acc_01).
> 
> Compares the intercompany ledgers of two related companies by reference
> number and lists one-sided entries and amount differences.
> 
> Input : two Excel/CSV files (or two sheets of one workbook) that each have
>         a reference column and an amount column.
> Output: Excel with sheets "Exceptions" (only problems) and "All" (every Ref).
> 
> Example
>     python ic_recon.py --a CoA.xlsx --b CoB.xlsx --out IC_Diff.xlsx
>     python ic_recon.py --a group.xlsx --sheet-a CoA --b group.xlsx --sheet-b CoB --b-sign -1
> 
> Assumptions (change with options)
>     --ref-col  Ref      reference / invoice number column
>     --amt-col  Amount   amount column
>     --b-sign   1        use -1 if company B books the opposite sign
>     Duplicate refs on the same side are summed first. Amounts rounded to 2 dp.
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--a`，必須）
- 工作表用 --sheet-a 揀

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**2. 第一張工作表（名稱任意）**（參數 `--b`，必須）
- 工作表用 --sheet-b 揀；欄名要同 A 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `exc.to_excel()` 輸出報表或檔案
- `out.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--a` | `-` | file for company A |
| `--b` | `-` | file for company B |
| `--sheet-a` | `-` | - |
| `--sheet-b` | `-` | - |
| `--ref-col` | `Ref` | - |
| `--amt-col` | `Amount` | - |
| `--b-sign` | `1.0` | - |
| `--tolerance` | `0.005` | - |
| `--out` | `IC_Diff.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def norm_key(s)`（第 39 行） — Text key: strip spaces, drop a trailing '.0' that Excel adds to numbers.
- 函式 `def load_side(path, sheet, ref_col, amt_col, sign)`（第 44 行）
- 函式 `def autofit(ws, money_cols)`（第 56 行）
- 函式 `def main()`（第 67 行）

## 執行方式
```powershell
python store/excel/ic_recon.py --a <值> --b <值>
```

---

## 已離職與停用用戶權限覆核

- **檔案路徑**：`store/excel/leaver_access_review.py`
- **分類**：📊 Excel / 對數
- **規模**：250 行 · 12162 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較員工狀態檔同系統帳戶，列出離職仍啟用、冇對應員工同重複帳戶。

> **程式碼內註解（Docstring）**：
> 已離職與停用用戶權限覆核 (covers n300_py_097)
> 
> 比較員工狀態檔同系統帳戶，列出離職仍啟用、冇對應員工同重複帳戶。
> 
> Input :
>     --staff      員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填）
>     --accounts   系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填）
>     --left       視為離職嘅狀態（預設 Left;Terminated;Resigned;Inactive;離職）
>     --active     視為帳戶仍然有效（預設 Active;Enabled;啟用）
>     --idle       幾多日冇登入就提示（預設 90）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Leaver_Access.xlsx，工作表：Issues、Summary；只作覆核，唔會停用帳戶
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python leaver_access_review.py --staff staff.xlsx --accounts accounts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--staff`，必須）
- 員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Staff ID | 必填 | - |
| Status | 必填 | 狀態 |
| Name | 可選 | 姓名、名稱 |
| Last Day | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--accounts`，必須）
- 系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Staff ID | 必填 | - |
| Status | 必填 | 狀態 |
| Last Login | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Staff ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--staff` | `-` | 員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填） |
| `--accounts` | `-` | 系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填） |
| `--left` | `Left;Terminated;Resigned;Inactive;離職` | 視為離職嘅狀態 |
| `--active` | `Active;Enabled;啟用` | 視為帳戶仍然有效 |
| `--idle` | `90` | 幾多日冇登入就提示 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 104 行）
- 函式 `def day(series)`（第 108 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 178 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 183 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 229 行）

## 執行方式
```powershell
python store/excel/leaver_access_review.py --staff <值> --accounts <值>
```

---

## Excel 多工作表一鍵合併成單一總表

- **檔案路徑**：`store/excel/merge_sheets.py`
- **分類**：📊 Excel / 對數
- **規模**：104 行 · 4415 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動合併同一活頁簿內所有 Sheet 並附上 `_SheetName` 欄。

> **程式碼內註解（Docstring）**：
> Merge every sheet of a workbook into one table with a _SheetName column (covers py_xl_02).
> 
> Input : one .xlsx (all sheets), or --folder to merge the first sheet (or all
>         sheets with --all-sheets) of every Excel/CSV file in a folder.
>         Columns are lined up by header name (case / spaces ignored); a sheet
>         missing a column gets blanks. Sheets whose names match --skip
>         (regex) are left out, e.g. --skip "Summary|TOC".
> Output: one .xlsx "Merged" (+ "Sources" with row counts per sheet/file).
> 
> Example
>     python merge_sheets.py --input branches.xlsx --out merged.xlsx
>     python merge_sheets.py --folder monthly_reports --all-sheets --skip "Cover|Notes"
>     python merge_sheets.py --input data.xlsx --header-row 3     (headers on row 3)
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 每張工作表都會合併，欄名一樣先會排埋同一欄；標題列用 --header-row 改

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，同其他來源揀一樣）
- Excel / CSV 資料夾；讀全部工作表要加 --all-sheets

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `merged.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | workbook to merge |
| `--folder` | `-` | merge files in this folder instead |
| `--all-sheets` | `-` | with --folder: every sheet, not just the first |
| `--skip` | `-` | regex of sheet names to skip |
| `--header-row` | `1` | - |
| `--out` | `Merged.xlsx` | - |

## 程式結構
- 函式 `def norm(c)`（第 28 行）
- 函式 `def main()`（第 32 行）

## 執行方式
```powershell
python store/excel/merge_sheets.py --input <值> --folder <值>
```

---

## 自動產生月度趨勢圖並嵌入 Excel

- **檔案路徑**：`store/excel/monthly_trend_chart.py`
- **分類**：📊 Excel / 對數
- **規模**：114 行 · 4576 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
於報表工作表直接插入折線圖/柱狀圖（免人手畫圖）。

> **程式碼內註解（Docstring）**：
> Add native Excel line / column charts of monthly trends (covers py_xl_10).
> 
> The charts are real Excel charts (not pictures), so they update if you
> change the numbers later.
> 
> Input : a workbook with a table: first column = month / label, other
>         columns = series (e.g. Revenue, Cost, Profit), header in row 1.
>         Or --from-transactions: a transaction list (Date, Amount[, Category])
>         is first summed by month into a new sheet "Monthly".
> Output: same workbook saved as <name>_charts.xlsx with
>           - a line chart of all series
>           - a clustered column chart of all series
>         placed to the right of the table (or on sheet --chart-sheet).
> 
> Example
>     python monthly_trend_chart.py --input kpi.xlsx --sheet KPI
>     python monthly_trend_chart.py --input gl.xlsx --from-transactions --date-col Date --value-col Amount --cat-col Type
> 
> Dependencies: openpyxl (pandas only for --from-transactions)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 第一欄係月份／標籤，其他欄係系列；第 1 列標題

**2. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 用 --from-transactions（交易明細）先係呢個格式

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--value-col` |
| （你用 --cat-col 填嘅欄名） | 可選 | `--cat-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--from-transactions` | `-` | - |
| `--date-col` | `Date` | - |
| `--value-col` | `Amount` | - |
| `--cat-col` | `-` | - |
| `--title` | `Monthly trend` | - |
| `--chart-sheet` | `-` | put charts on this (new) sheet |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 31 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def build_monthly(path, sheet, date_col, value_col, cat_col)`（第 36 行）
- 函式 `def main()`（第 57 行）

## 執行方式
```powershell
python store/excel/monthly_trend_chart.py --input <值> --sheet <值>
```

---

## 角色權限矩陣與系統匯出比較

- **檔案路徑**：`store/excel/perm_matrix_compare.py`
- **分類**：📊 Excel / 對數
- **規模**：197 行 · 9843 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較已批核權限矩陣同系統角色匯出，列出多咗、少咗同未定義權限。

> **程式碼內註解（Docstring）**：
> 角色權限矩陣與系統匯出比較 (covers n300_py_091)
> 
> 比較已批核權限矩陣同系統角色匯出，列出多咗、少咗同未定義權限。
> 
> Input :
>     --matrix     已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y（必填）
>     --system     系統角色匯出表，欄位：Role、Permission（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Permission_Compare.xlsx，工作表：Differences、By Role
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python perm_matrix_compare.py --matrix matrix.xlsx --system system.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--matrix`，必須）
- 已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Permission | 必填 | 權限 |
| Role | 可選 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--system`，必須）
- 系統角色匯出表，欄位：Role、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Permission | 必填 | 權限 |

**唔同名點算**：欄名唔同：填 --map，例如 Permission=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--matrix` | `-` | 已批核矩陣表：欄位 Role、Permission；或者 Permission 做首欄、每個角色一欄並填 Y（必填） |
| `--system` | `-` | 系統角色匯出表，欄位：Role、Permission（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 180 行）

## 執行方式
```powershell
python store/excel/perm_matrix_compare.py --matrix <值> --system <值>
```

---

## 正面與負面權限個案自動產生

- **檔案路徑**：`store/excel/perm_test_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：197 行 · 9721 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由權限矩陣為每個角色產生可以做同不可以做嘅個案，附預期訊息。

> **程式碼內註解（Docstring）**：
> 正面與負面權限個案自動產生 (covers n300_py_094)
> 
> 由權限矩陣為每個角色產生可以做同不可以做嘅個案，附預期訊息。
> 
> Input :
>     --matrix     權限矩陣表：Permission 做首欄、每個角色一欄並填 Y；或者欄位 Role、Permission（必填）
>     --prefix     個案編號字首（預設 SEC）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Permission_Cases.xlsx，每個角色對每個權限一個可以做或者唔可以做嘅個案
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python perm_test_cases.py --matrix matrix.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--matrix`，必須）
- 權限矩陣表：Permission 做首欄、每個角色一欄並填 Y；或者欄位 Role、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Permission | 必填 | 權限 |
| Role | 可選 | 角色 |

**唔同名點算**：欄名唔同：填 --map，例如 Permission=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--matrix` | `-` | 權限矩陣表：Permission 做首欄、每個角色一欄並填 Y；或者欄位 Role、Permission（必填） |
| `--prefix` | `SEC` | 個案編號字首 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 180 行）

## 執行方式
```powershell
python store/excel/perm_test_cases.py --matrix <值> --prefix <值>
```

---

## 多維度樞紐匯總 (Pivot Summary Generator)

- **檔案路徑**：`store/excel/pivot_summary.py`
- **分類**：📊 Excel / 對數
- **規模**：110 行 · 4866 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵產生按月份 x 類別交叉總表並附上小計。

> **程式碼內註解（Docstring）**：
> Month x category summary table with subtotals and grand totals (covers py_xl_08).
> 
> Input : transaction list (Excel/CSV) with a date, one or two category
>         columns and an amount.
> Output: Excel
>           "Pivot"   rows = category (and sub-category with subtotals),
>                     columns = months (yyyy-mm) [or quarters], Total column,
>                     grand total row; subtotal rows bold
>           "Data"    the cleaned rows used
> Options
>     --rows "Department"            one level
>     --rows "Department,Account"    two levels -> subtotal per Department
>     --period month|quarter|year
>     --agg sum|count|mean
> 
> Example
>     python pivot_summary.py --input gl_2026.xlsx --date-col Date --rows "Cost Centre" --value-col Amount
>     python pivot_summary.py --input sales.csv --rows "Region,Product" --period quarter
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- --rows 填 1 至 2 個分類欄

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--value-col` |
| （你用 --rows 填嘅欄名） | 必填 | `--rows` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--date-col` | `Date` | - |
| `--rows` | `-` | 1 or 2 columns, comma separated |
| `--value-col` | `Amount` | - |
| `--period` | `month` | - |
| `--agg` | `sum` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Pivot_Summary.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 32 行）
- 函式 `def main()`（第 39 行）

## 執行方式
```powershell
python store/excel/pivot_summary.py --input <值> --sheet <值>
```

---

## 新舊報表數值自動比對

- **檔案路徑**：`store/excel/report_diff.py`
- **分類**：📊 Excel / 對數
- **規模**：270 行 · 12367 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定嘅鍵值欄同容忍值比較兩份報表，忽略欄次序同格式，輸出逐格差異。

> **程式碼內註解（Docstring）**：
> 新舊報表數值自動比對 (covers n300_py_076)
> 
> 按設定嘅鍵值欄同容忍值比較兩份報表，忽略欄次序同格式，輸出逐格差異。
> 
> Input :
>     --old        舊報表檔（必填）
>     --new        新報表檔（必填）
>     --keys       鍵值欄，用 ; 分隔（必填）
>     --tol        數字容忍差額（預設 0.01）
>     --ignore     唔比較嘅欄位，用 ; 分隔
>     --header     標題喺第幾列（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Report_Diff.xlsx，工作表：Cell Differences、Rows、Columns
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_diff.py --old old.xlsx --new new.xlsx --keys keys
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- 其他欄逐欄比較；標題列用 --header 改

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --keys 填嘅欄名） | 必填 | `--keys` |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）
- 欄名要同舊報表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --keys 填嘅欄名） | 必填 | `--keys` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊報表檔（必填） |
| `--new` | `-` | 新報表檔（必填） |
| `--keys` | `-` | 鍵值欄，用 ; 分隔（必填） |
| `--tol` | `0.01` | 數字容忍差額 |
| `--ignore` | `-` | 唔比較嘅欄位，用 ; 分隔 |
| `--header` | `1` | 標題喺第幾列 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 132 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 137 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 149 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 189 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 195 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 211 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 216 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 230 行）
- 函式 `def main()`（第 249 行）

## 執行方式
```powershell
python store/excel/report_diff.py --old <值> --new <值>
```

---

## 報表權限過濾結果核對

- **檔案路徑**：`store/excel/report_role_filter.py`
- **分類**：📊 Excel / 對數
- **規模**：227 行 · 11422 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較不同角色匯出同一報表嘅公司、部門同列數，確認只見到獲授權資料。

> **程式碼內註解（Docstring）**：
> 報表權限過濾結果核對 (covers n300_py_088)
> 
> 比較不同角色匯出同一報表嘅公司、部門同列數，確認只見到獲授權資料。
> 
> Input :
>     --folder     各角色匯出檔資料夾，檔名就係角色名稱（必填）
>     --matrix     授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填）
>     --full       完整報表（用嚟核對應該見到幾多列）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Role_Filter_Check.xlsx，工作表：Summary、Unauthorised Rows、Missing Rows
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_role_filter.py --folder folder --matrix matrix.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 各角色匯出檔資料夾，檔名＝角色名稱

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**2. 第一張工作表（名稱任意）**（參數 `--matrix`，必須）
- 授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**3. 第一張工作表（名稱任意）**（參數 `--full`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Company | 必填 | 公司 |
| Department | 可選 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Company=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 各角色匯出檔資料夾，檔名就係角色名稱（必填） |
| `--matrix` | `-` | 授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填） |
| `--full` | `-` | 完整報表（用嚟核對應該見到幾多列） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 106 行）
- 函式 `def out_path(out, src, name)`（第 117 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 129 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 169 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 209 行）

## 執行方式
```powershell
python store/excel/report_role_filter.py --folder <值> --matrix <值>
```

---

## 報表欄位規格符合度檢查

- **檔案路徑**：`store/excel/report_spec_check.py`
- **分類**：📊 Excel / 對數
- **規模**：254 行 · 12208 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
核對報表欄名、次序、日期格式、小數位同必有欄位是否符合規格表。

> **程式碼內註解（Docstring）**：
> 報表欄位規格符合度檢查 (covers n300_py_078)
> 
> 核對報表欄名、次序、日期格式、小數位同必有欄位是否符合規格表。
> 
> Input :
>     --report     系統匯出報表（必填）
>     --spec       規格表，欄位：Field、Type（text / number / date），可加 Required、Decimals、Format（日期，例如 yyyy-mm-dd）、MaxLen（必填）
>     --header     標題喺第幾列（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Report_Spec_Check.xlsx，工作表：Columns（欄名同次序）、Values（內容問題，每欄最多 200 個）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_spec_check.py --report report.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--report`，必須）
- 系統匯出報表；欄名要同規格表嘅 Field 一樣；標題列用 --header 改

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 規格表，欄位：Field、Type（text / number / date），可加 Required、Decimals、Format（日期，例如 yyyy-mm-dd）、MaxLen

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| Decimals | 可選 | - |
| Format | 可選 | - |
| MaxLen | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--report` | `-` | 系統匯出報表（必填） |
| `--spec` | `-` | 規格表，欄位：Field、Type（text / number / date），可加 Required、Decimals、Format（日期，例如 yyyy-mm-dd）、MaxLen（必填） |
| `--header` | `1` | 標題喺第幾列 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 115 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 128 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 140 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 180 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 186 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 191 行）
- 函式 `def main()`（第 236 行）

## 執行方式
```powershell
python store/excel/report_spec_check.py --report <值> --spec <值>
```

---

## 報表總數回溯交易明細核對

- **檔案路徑**：`store/excel/report_total_trace.py`
- **分類**：📊 Excel / 對數
- **規模**：243 行 · 11715 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由明細重新計算小計同總計，對返系統報表，指出邊個分組對唔上。

> **程式碼內註解（Docstring）**：
> 報表總數回溯交易明細核對 (covers n300_py_077)
> 
> 由明細重新計算小計同總計，對返系統報表，指出邊個分組對唔上。
> 
> Input :
>     --report     系統報表，有分組欄同金額欄（必填）
>     --detail     交易明細，有相同分組欄同金額欄（必填）
>     --group      分組欄，用 ; 分隔，例如 Company;Account（必填）
>     --amount-col 金額欄名（兩份表相同）（預設 Amount）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Report_Total_Trace.xlsx，工作表：Groups、Totals；報表入面寫住 Total 或合計嘅列會當總計
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python report_total_trace.py --report report.xlsx --detail detail --group group
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--report`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --group 填嘅欄名） | 必填 | `--group` |
| Amount | 必填 | `--amount-col` |

**2. 第一張工作表（名稱任意）**（參數 `--detail`，必須）
- 分組欄名要同報表一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --group 填嘅欄名） | 必填 | `--group` |
| Amount | 必填 | `--amount-col` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--report` | `-` | 系統報表，有分組欄同金額欄（必填） |
| `--detail` | `-` | 交易明細，有相同分組欄同金額欄（必填） |
| `--group` | `-` | 分組欄，用 ; 分隔，例如 Company;Account（必填） |
| `--amount-col` | `Amount` | 金額欄名（兩份表相同） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 138 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 178 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def sums(d, cols, amount)`（第 184 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 223 行）

## 執行方式
```powershell
python store/excel/report_total_trace.py --report <值> --detail <值>
```

---

## Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描

- **檔案路徑**：`store/excel/scan_formula_errors.py`
- **分類**：📊 Excel / 對數
- **規模**：99 行 · 4125 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描成個資料夾所有 Excel，列出有公式錯誤嘅位置。

> **程式碼內註解（Docstring）**：
> Scan a folder of Excel files for #REF!, #DIV/0!, #N/A ... (covers py_xl_09).
> 
> How it works: openpyxl reads each workbook twice
>   * with data_only=True  -> the values Excel saved (shows the error results)
>   * normally             -> the formulas (to show what caused the error)
> It also flags formulas that contain "#REF!" in their text (a deleted range),
> even if the cached value looks fine.
> Note: values are the ones saved by Excel at the last save. A file created
> by a script and never opened in Excel has no saved values; those cells show
> as "not calculated" and only the #REF! text check applies.
> 
> Output: Formula_Errors.xlsx with File, Sheet, Cell, Error, Formula and a
>         summary by file and error type. Sub-folders included with --recursive.
> 
> Example
>     python scan_formula_errors.py --folder "Month end 2026-12"
>     python scan_formula_errors.py --folder reports --recursive --out errors.xlsx
> 
> Dependencies: openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Excel 檔資料夾，工作表名同欄位不限

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `collections`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--recursive` | `-` | - |
| `--out` | `Formula_Errors.xlsx` | - |

## 程式結構
- 函式 `def scan(path)`（第 33 行）
- 函式 `def main()`（第 60 行）

## 執行方式
```powershell
python store/excel/scan_formula_errors.py --folder <值> --recursive <值>
```

---

## Excel 工作表批量轉獨立 CSV (UTF-8 BOM)

- **檔案路徑**：`store/excel/sheets_to_csv.py`
- **分類**：📊 Excel / 對數
- **規模**：75 行 · 3093 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
確保中文唔亂碼，將每個工作表拆出獨立 `.csv`。

> **程式碼內註解（Docstring）**：
> Excel 工作表批量轉獨立 CSV UTF-8 BOM (covers py2_xl_04)
> 
> Input : --file workbook.xlsx (or --folder of workbooks). Formulas are exported
>         as the values Excel last saved (open and save the file in Excel first
>         if it was made by a program that does not calculate). Hidden sheets are
>         skipped unless --include-hidden.
> Output: one CSV per sheet in --out-dir (default "csv_out"), named
>         <workbook>__<sheet>.csv, UTF-8 with BOM so Excel shows Chinese correctly.
>         Dates are written as YYYY-MM-DD (YYYY-MM-DD HH:MM when they have a time),
>         numbers without thousand separators, empty trailing rows and columns removed.
> 
> Example
>     python sheets_to_csv.py --file tb_dec.xlsx
>     python sheets_to_csv.py --folder exports --out-dir csv --include-hidden
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--file`，同其他來源揀一樣）
- 任何工作表，欄位不限

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Excel 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--include-hidden` | `-` | - |
| `--out-dir` | `csv_out` | - |

## 程式結構
- 函式 `def cell_out(v)`（第 28 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/excel/sheets_to_csv.py --file <值> --folder <值>
```

---

## 職責分離 (SoD) 衝突檢查

- **檔案路徑**：`store/excel/sod_conflicts.py`
- **分類**：📊 Excel / 對數
- **規模**：201 行 · 10584 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按衝突規則表（例如建立供應商同批核付款）檢查每個用戶，列出涉及角色同權限。

> **程式碼內註解（Docstring）**：
> 職責分離 (SoD) 衝突檢查 (covers n300_py_092)
> 
> 按衝突規則表（例如建立供應商同批核付款）檢查每個用戶，列出涉及角色同權限。
> 
> Input :
>     --users      用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填）
>     --roles      角色權限表，欄位：Role、Permission（必填）
>     --rules      衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填）
>     --approved   已批准例外表，欄位：User、Permission A、Permission B
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     SoD_Conflicts.xlsx，工作表：Conflicts、By User、Role Conflicts（單一角色本身有衝突）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python sod_conflicts.py --users users.xlsx --roles roles.xlsx --rules rules.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--users`，必須）
- 用戶角色表，欄位：User、Role（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Role | 必填 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--roles`，必須）
- 角色權限表，欄位：Role、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Permission | 必填 | 權限 |

**3. 第一張工作表（名稱任意）**（參數 `--rules`，必須）
- 衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Permission A | 必填 | - |
| Permission B | 必填 | - |
| Risk | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**4. 第一張工作表（名稱任意）**（參數 `--approved`，可選）
- 已批准例外表，欄位：User、Permission A、Permission B

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Permission A | 必填 | - |
| Permission B | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--users` | `-` | 用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填） |
| `--roles` | `-` | 角色權限表，欄位：Role、Permission（必填） |
| `--rules` | `-` | 衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填） |
| `--approved` | `-` | 已批准例外表，欄位：User、Permission A、Permission B |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 182 行）

## 執行方式
```powershell
python store/excel/sod_conflicts.py --users <值> --roles <值>
```

---

## 總表按部門 / 客戶自動分拆成多份獨立 Excel

- **檔案路徑**：`store/excel/split_by_column.py`
- **分類**：📊 Excel / 對數
- **規模**：100 行 · 4246 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將月結總表按 Department 或 Client 欄位自動拆開，每間公司/部門各自輸出一份 .xlsx 檔案，方便分別電郵發出。

> **程式碼內註解（Docstring）**：
> Split one master sheet into one .xlsx per department / client (covers idea_excel_split, py_xl_01).
> 
> Input : Excel/CSV master table; --by is the column to split on.
> Output: folder with <value>_<yyyymmdd>.xlsx for each distinct value, same
>         columns, header bold, frozen, auto width, amounts formatted.
>         A summary file _split_summary.csv (value, rows, file, total of --sum-col).
> 
> Example
>     python split_by_column.py --input month_end.xlsx --by Department --out-dir split
>     python split_by_column.py --input ar.xlsx --by Client --sum-col Amount --keep-formats
> 
> --keep-formats copies number formats / column widths from the master sheet
> (Excel input only; slower). Blank values go to "_Blank".
> Characters not allowed in file names are replaced with "_".
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 其他欄照輸出

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --by 填嘅欄名） | 必填 | `--by` |
| （你用 --sum-col 填嘅欄名） | 可選 | `--sum-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `part.to_excel()` 輸出報表或檔案
- `to_csv()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--by` | `-` | column to split on |
| `--out-dir` | `split_output` | - |
| `--sum-col` | `-` | optional amount column to total in the summary |
| `--keep-formats` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def safe(s)`（第 37 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/excel/split_by_column.py --input <值> --sheet <值>
```

---

## 臨時權限到期與回收檢查

- **檔案路徑**：`store/excel/temp_access_expiry.py`
- **分類**：📊 Excel / 對數
- **規模**：223 行 · 10809 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取 UAT 臨時授權清單，列出就到期、已逾期同系統仍然有效嘅權限。

> **程式碼內註解（Docstring）**：
> 臨時權限到期與回收檢查 (covers n300_py_105)
> 
> 讀取 UAT 臨時授權清單，列出就到期、已逾期同系統仍然有效嘅權限。
> 
> Input :
>     --grants     臨時授權清單，欄位：User、Permission、Expiry，可加 Approver、Reason、Revoked（必填）
>     --system     系統現有權限表，欄位：User、Permission
>     --days       幾多日內到期先提示（預設 7）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Temp_Access.xlsx，按緊急程度排序；只作檢查，唔會改權限
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python temp_access_expiry.py --grants grants.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--grants`，必須）
- 臨時授權清單，欄位：User、Permission、Expiry，可加 Approver、Reason、Revoked

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Permission | 必填 | 權限 |
| Expiry | 必填 | - |
| Approver | 可選 | - |
| Reason | 可選 | - |
| Revoked | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--system`，可選）
- 系統現有權限表，欄位：User、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Permission | 必填 | 權限 |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--grants` | `-` | 臨時授權清單，欄位：User、Permission、Expiry，可加 Approver、Reason、Revoked（必填） |
| `--system` | `-` | 系統現有權限表，欄位：User、Permission |
| `--days` | `7` | 幾多日內到期先提示 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/excel/temp_access_expiry.py --grants <值> --system <值>
```

---

## 三方對數 (PO vs GRN vs Invoice)

- **檔案路徑**：`store/excel/three_way_match.py`
- **分類**：📊 Excel / 對數
- **規模**：134 行 · 6351 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動比對採購單、收貨單與供應商發票數量及單價差異。

> **程式碼內註解（Docstring）**：
> 三方對數 PO vs GRN vs Invoice (covers py2_acc_09)
> 
> Input : three files (Excel/CSV), each with PO No. and Item columns:
>           --po       PO No., Item, Qty, Unit Price
>           --grn      PO No., Item, Qty            (goods received, many GRNs summed)
>           --invoice  PO No., Item, Qty, Unit Price (many invoices summed; price = weighted)
>         Tolerances: --qty-tol (units, default 0) and --price-tol (%, default 0.5).
> Output: Excel with
>           "Match"      one row per PO line: ordered, received, invoiced qty and price,
>                        amount, Status (MATCHED / QTY: INV>GRN / PRICE DIFF / NO GRN /
>                        NO INVOICE / NOT ON PO ...)
>           "Exceptions" only lines that are not MATCHED
>           "Summary"    count and amount by Status
> 
> Example
>     python three_way_match.py --po po.xlsx --grn grn.xlsx --invoice inv.xlsx
>     python three_way_match.py --po po.csv --grn grn.csv --invoice inv.csv --qty-tol 1 --price-tol 1
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--po`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |
| Unit Price | 必填 | `--price-col` |

**2. 第一張工作表（名稱任意）**（參數 `--grn`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |

**3. 第一張工作表（名稱任意）**（參數 `--invoice`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PO No. | 必填 | `--po-col` |
| Item | 必填 | `--item-col` |
| Qty | 必填 | `--qty-col` |
| Unit Price | 必填 | `--price-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--po` | `-` | - |
| `--grn` | `-` | - |
| `--invoice` | `-` | - |
| `--po-col` | `PO No.` | - |
| `--item-col` | `Item` | - |
| `--qty-col` | `Qty` | - |
| `--price-col` | `Unit Price` | - |
| `--qty-tol` | `0` | - |
| `--price-tol` | `0.5` | %% |
| `--out` | `three_way_match.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 27 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 55 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def load(path, a, with_price)`（第 66 行）
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/excel/three_way_match.py --po <值> --grn <值>
```

---

## 培訓出席與測試資格核對

- **檔案路徑**：`store/excel/training_check.py`
- **分類**：📊 Excel / 對數
- **規模**：205 行 · 10314 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較培訓出席紀錄同測試員名單，列出未受訓但已分派個案嘅人。

> **程式碼內註解（Docstring）**：
> 培訓出席與測試資格核對 (covers n300_py_118)
> 
> 比較培訓出席紀錄同測試員名單，列出未受訓但已分派個案嘅人。
> 
> Input :
>     --training   培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date（必填）
>     --testers    測試員分派表，欄位：Name、Case ID，可加 Module（必填）
>     --courses    模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Training_Check.xlsx，工作表：Testers、Affected Cases、Untrained
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python training_check.py --training training.xlsx --testers testers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--training`，必須）
- 培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Course | 必填 | - |
| Attended | 必填 | - |
| Date | 可選 | 日期 |

**2. 第一張工作表（名稱任意）**（參數 `--testers`，必須）
- 測試員分派表，欄位：Name、Case ID，可加 Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 可選 | 模組、功能模組 |

**3. 第一張工作表（名稱任意）**（參數 `--courses`，可選）
- 模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Course | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Name=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--training` | `-` | 培訓出席表，欄位：Name、Course、Attended（Y / N），可加 Date（必填） |
| `--testers` | `-` | 測試員分派表，欄位：Name、Case ID，可加 Module（必填） |
| `--courses` | `-` | 模組所需課程表，欄位：Module、Course（留空就只檢查有冇出席任何培訓） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 99 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 104 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 116 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 156 行）
- 函式 `def main()`（第 187 行）

## 執行方式
```powershell
python store/excel/training_check.py --training <值> --testers <值>
```

---

## UAT 測試帳戶準備狀況檢查

- **檔案路徑**：`store/excel/uat_account_ready.py`
- **分類**：📊 Excel / 對數
- **規模**：227 行 · 11169 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比對個案所需角色同已建立帳戶，列出欠缺、停用、過期或者多人共用帳戶。

> **程式碼內註解（Docstring）**：
> UAT 測試帳戶準備狀況檢查 (covers n300_py_093)
> 
> 比對個案所需角色同已建立帳戶，列出欠缺、停用、過期或者多人共用帳戶。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Role（多個用 ; 分隔）（必填）
>     --accounts   測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）（必填）
>     --until      UAT 完結日，帳戶要有效到嗰日（留空就係今日）
>     --active     視為可用嘅狀態（預設 Active;Enabled;啟用;有效）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Account_Ready.xlsx，工作表：Roles、Accounts、Blocked Cases
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_account_ready.py --cases cases.xlsx --accounts accounts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Role（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Role | 必填 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--accounts`，必須）
- 測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Role | 必填 | 角色 |
| Status | 必填 | 狀態 |
| Expiry | 可選 | - |
| Tester | 可選 | 測試員、Tested By |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Role（多個用 ; 分隔）（必填） |
| `--accounts` | `-` | 測試帳戶表，欄位：User、Role、Status，可加 Expiry、Tester（使用人，多個用 ; 分隔）（必填） |
| `--until` | `-` | UAT 完結日，帳戶要有效到嗰日（留空就係今日） |
| `--active` | `Active;Enabled;啟用;有效` | 視為可用嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def day(series)`（第 106 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 119 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 124 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 136 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 176 行）
- 函式 `def main()`（第 208 行）

## 執行方式
```powershell
python store/excel/uat_account_ready.py --cases <值> --accounts <值>
```

---

## 按測試員能力與時間自動分派個案

- **檔案路徑**：`store/excel/uat_assign_testers.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 10343 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入測試員可用時數、熟悉模組同個案估時，平均分派並標示超出負荷嘅人。

> **程式碼內註解（Docstring）**：
> 按測試員能力與時間自動分派個案 (covers n300_py_010)
> 
> 輸入測試員可用時數、熟悉模組同個案估時，平均分派並標示超出負荷嘅人。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Hours，可加 Module、Priority（必填）
>     --testers    測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Assignment.xlsx，工作表：Assignment、Load
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_assign_testers.py --cases cases.xlsx --testers testers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Hours，可加 Module、Priority

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Hours | 必填 | 時數、工時 |
| Module | 可選 | 模組、功能模組 |
| Priority | 可選 | 優先級、優先次序 |

**2. 第一張工作表（名稱任意）**（參數 `--testers`，必須）
- 測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Hours | 必填 | 時數、工時 |
| Module | 可選 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Hours，可加 Module、Priority（必填） |
| `--testers` | `-` | 測試員表，欄位：Name、Hours（可用時數），可加 Module（熟悉模組，多個用 ; 分隔）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 98 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 113 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_assign_testers.py --cases <值> --testers <值>
```

---

## 故意錯誤資料包產生器（負面測試）

- **檔案路徑**：`store/excel/uat_bad_data_pack.py`
- **分類**：📊 Excel / 對數
- **規模**：247 行 · 11503 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由一份正確匯入檔產生多個錯誤版本，例如缺欄、錯日期、負數、超長文字，並附每檔預期錯誤說明。

> **程式碼內註解（Docstring）**：
> 故意錯誤資料包產生器（負面測試） (covers n300_py_018)
> 
> 由一份正確匯入檔產生多個錯誤版本，例如缺欄、錯日期、負數、超長文字，並附每檔預期錯誤說明。
> 
> Input :
>     --good       一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填）
>     --required   必填欄位，用 ; 分隔（留空就用冇空白嘅欄位）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Bad_Data 資料夾，每個檔案只有一種錯誤，另有 00_Manifest.xlsx 說明預期錯誤
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_bad_data_pack.py --good good.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--good`，必須）
- 一份可以成功匯入嘅正確檔案，欄位不限；必填欄用 --required 指定

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `x.to_csv()` 輸出報表或檔案
- `x.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--good` | `-` | 一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填） |
| `--required` | `-` | 必填欄位，用 ; 分隔（留空就用冇空白嘅欄位） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 131 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 136 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 148 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 188 行）
- 函式 `def main()`（第 230 行）

## 執行方式
```powershell
python store/excel/uat_bad_data_pack.py --good <值> --required <值>
```

---

## 邊界值個案自動產生器

- **檔案路徑**：`store/excel/uat_boundary_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：229 行 · 11102 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取欄位規格（最短、最長、最小、最大、必填），產生剛好、少一、多一同空白值嘅測試個案同預期結果。

> **程式碼內註解（Docstring）**：
> 邊界值個案自動產生器 (covers n300_py_004)
> 
> 讀取欄位規格（最短、最長、最小、最大、必填），產生剛好、少一、多一同空白值嘅測試個案同預期結果。
> 
> Input :
>     --spec       欄位規格表，欄位：Field、Type（text / number / date），可加 Min、Max、MinLen、MaxLen、Required、Step（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Boundary.xlsx，每個限值有剛好、少一、多一個案，另有空白值個案
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_boundary_cases.py --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 欄位規格表，欄位：Field、Type（text / number / date），可加 Min、Max、MinLen、MaxLen、Required、Step

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Min | 可選 | - |
| Max | 可選 | - |
| MinLen | 可選 | - |
| MaxLen | 可選 | - |
| Required | 可選 | - |
| Step | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--spec` | `-` | 欄位規格表，欄位：Field、Type（text / number / date），可加 Min、Max、MinLen、MaxLen、Required、Step（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 99 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 114 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 127 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 139 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 179 行）
- 函式 `def main()`（第 213 行）

## 執行方式
```powershell
python store/excel/uat_boundary_cases.py --spec <值> --map <值>
```

---

## 測試進度 Burndown 與預計完成日

- **檔案路徑**：`store/excel/uat_burndown.py`
- **分類**：📊 Excel / 對數
- **規模**：232 行 · 11583 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按計劃同實際每日執行數量畫 Burndown 圖，並按近期速度推算完成日期。

> **程式碼內註解（Docstring）**：
> 測試進度 Burndown 與預計完成日 (covers n300_py_109)
> 
> 按計劃同實際每日執行數量畫 Burndown 圖，並按近期速度推算完成日期。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Result、Date（執行日期）（必填）
>     --start      計劃開始日（必填）
>     --end        計劃完成日（必填）
>     --asof       計至邊日（留空就係今日）
>     --days       用最近幾多個工作日計速度（預設 5）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Burndown.xlsx，有每日剩餘數量、折線圖同預計完成日
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_burndown.py --cases cases.xlsx --start start --end end
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Result、Date（執行日期）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 必填 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Result、Date（執行日期）（必填） |
| `--start` | `-` | 計劃開始日（必填） |
| `--end` | `-` | 計劃完成日（必填） |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--days` | `5` | 用最近幾多個工作日計速度 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 104 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 117 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 129 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def verdict(v)`（第 169 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def run(a)`（第 181 行）
- 函式 `def main()`（第 212 行）

## 執行方式
```powershell
python store/excel/uat_burndown.py --cases <值> --start <值>
```

---

## 測試個案品質檢查 (Lint)

- **檔案路徑**：`store/excel/uat_case_lint.py`
- **分類**：📊 Excel / 對數
- **規模**：195 行 · 9591 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描個案表，標示缺少前置條件、步驟冇編號、預期結果含糊（例如正常、OK）同編號重複嘅個案。

> **程式碼內註解（Docstring）**：
> 測試個案品質檢查 (Lint) (covers n300_py_007)
> 
> 掃描個案表，標示缺少前置條件、步驟冇編號、預期結果含糊（例如正常、OK）同編號重複嘅個案。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Steps、Expected，可加 Title、Precondition（必填）
>     --vague      視為含糊嘅預期結果，用 ; 分隔（預設 正常;OK;成功;沒問題;冇問題;works;as-expected）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Case_Lint.xlsx，工作表：Issues、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_case_lint.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Steps、Expected，可加 Title、Precondition

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Steps | 必填 | 步驟、測試步驟 |
| Expected | 必填 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |
| Precondition | 可選 | 前置條件 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Steps、Expected，可加 Title、Precondition（必填） |
| `--vague` | `正常;OK;成功;沒問題;冇問題;works;as-expected` | 視為含糊嘅預期結果，用 ; 分隔 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 178 行）

## 執行方式
```powershell
python store/excel/uat_case_lint.py --cases <值> --vague <值>
```

---

## 需求清單自動展開成 UAT 測試個案骨架

- **檔案路徑**：`store/excel/uat_case_skeleton.py`
- **分類**：📊 Excel / 對數
- **規模**：184 行 · 9109 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取需求表（編號、描述、角色），每條需求產生正常、錯誤、邊界三類個案列，輸出可直接填寫嘅測試個案表。

> **程式碼內註解（Docstring）**：
> 需求清單自動展開成 UAT 測試個案骨架 (covers n300_py_001)
> 
> 讀取需求表（編號、描述、角色），每條需求產生正常、錯誤、邊界三類個案列，輸出可直接填寫嘅測試個案表。
> 
> Input :
>     --req        需求表，欄位：ID、Description，可加 Role、Module（必填）
>     --prefix     個案編號字首（預設 TC）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Cases.xlsx，每條需求有正常、錯誤、邊界三個待補充個案，執行欄留空
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_case_skeleton.py --req req.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--req`，必須）
- 需求表，欄位：ID、Description，可加 Role、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Description | 必填 | 描述、內容、說明 |
| Role | 可選 | 角色 |
| Module | 可選 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--req` | `-` | 需求表，欄位：ID、Description，可加 Role、Module（必填） |
| `--prefix` | `TC` | 個案編號字首 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 98 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 110 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 150 行）
- 函式 `def main()`（第 167 行）

## 執行方式
```powershell
python store/excel/uat_case_skeleton.py --req <值> --prefix <值>
```

---

## 兩版測試個案差異報告

- **檔案路徑**：`store/excel/uat_case_version_diff.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 9834 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按個案編號比較新舊版本，分開列出新增、刪除、步驟改動同預期結果改動，並標示要重測嘅個案。

> **程式碼內註解（Docstring）**：
> 兩版測試個案差異報告 (covers n300_py_014)
> 
> 按個案編號比較新舊版本，分開列出新增、刪除、步驟改動同預期結果改動，並標示要重測嘅個案。
> 
> Input :
>     --old        舊版個案表，欄位：Case ID、Steps、Expected（必填）
>     --new        新版個案表（必填）
>     --compare    另外要比較嘅欄位，用 ; 分隔
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Case_Diff.xlsx，工作表：Changes、Retest List
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_case_version_diff.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）
- --compare 填咗嘅欄都會比較

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Steps | 必填 | 步驟、測試步驟 |
| Expected | 必填 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |
| Precondition | 可選 | 前置條件 |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Steps | 必填 | 步驟、測試步驟 |
| Expected | 必填 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |
| Precondition | 可選 | 前置條件 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊版個案表，欄位：Case ID、Steps、Expected（必填） |
| `--new` | `-` | 新版個案表（必填） |
| `--compare` | `-` | 另外要比較嘅欄位，用 ; 分隔 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def many(v)`（第 104 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/uat_case_version_diff.py --old <值> --new <值>
```

---

## 變更請求影響範圍分析

- **檔案路徑**：`store/excel/uat_change_impact.py`
- **分類**：📊 Excel / 對數
- **規模**：247 行 · 11752 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入變更涉及嘅模組同欄位，對照個案標籤，列出受影響個案同建議回歸測試清單。

> **程式碼內註解（Docstring）**：
> 變更請求影響範圍分析 (covers n300_py_015)
> 
> 輸入變更涉及嘅模組同欄位，對照個案標籤，列出受影響個案同建議回歸測試清單。
> 
> Input :
>     --changes    變更表，欄位：Change ID、Module，可加 Field、Description（必填）
>     --cases      個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Impact.xlsx，工作表：Impacted Cases、Changes（標示冇個案覆蓋嘅變更）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_change_impact.py --changes changes.xlsx --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--changes`，必須）
- 變更表，欄位：Change ID、Module，可加 Field、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Change ID | 必填 | - |
| Module | 必填 | 模組、功能模組 |
| Field | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**2. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Module | 必填 | 模組、功能模組 |
| Steps | 可選 | 步驟、測試步驟 |
| Expected | 可選 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |
| Tags | 可選 | - |
| Priority | 可選 | 優先級、優先次序 |

**唔同名點算**：欄名唔同：填 --map，例如 Change ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--changes` | `-` | 變更表，欄位：Change ID、Module，可加 Field、Description（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID、Module，可加 Steps、Expected、Title、Tags、Priority（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 99 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 114 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 127 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 132 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 144 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 184 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 190 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def run(a)`（第 206 行）
- 函式 `def main()`（第 230 行）

## 執行方式
```powershell
python store/excel/uat_change_impact.py --changes <值> --cases <值>
```

---

## 測試資料完整性預檢

- **檔案路徑**：`store/excel/uat_data_precheck.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 10106 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
開始 UAT 前檢查每個個案引用嘅客戶、產品同訂單喺主檔入面係咪存在同有效。

> **程式碼內註解（Docstring）**：
> 測試資料完整性預檢 (covers n300_py_025)
> 
> 開始 UAT 前檢查每個個案引用嘅客戶、產品同訂單喺主檔入面係咪存在同有效。
> 
> Input :
>     --cases      個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填）
>     --master     主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填）
>     --id-col     主檔編號欄名（預設 ID）
>     --status-col 主檔狀態欄名（預設 Status）
>     --active     視為有效嘅狀態（預設 Active;啟用;有效;Open）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Data_Precheck.xlsx，工作表：Issues、Cases（可以開始或要處理）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_data_precheck.py --cases cases.xlsx --master master.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Data Type | 必填 | - |
| Data ID | 必填 | - |

**2. （同 Data Type 一樣嘅工作表名）**（參數 `--master`，必須）
- 每種資料一張工作表，例如 Customer、Vendor

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | `--id-col` |
| Status | 可選 | `--status-col` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填） |
| `--master` | `-` | 主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填） |
| `--id-col` | `ID` | 主檔編號欄名 |
| `--status-col` | `Status` | 主檔狀態欄名 |
| `--active` | `Active;啟用;有效;Open` | 視為有效嘅狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def many(v)`（第 105 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 110 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 122 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 162 行）
- 函式 `def main()`（第 189 行）

## 執行方式
```powershell
python store/excel/uat_data_precheck.py --cases <值> --master <值>
```

---

## 月尾年尾日期邊界資料集

- **檔案路徑**：`store/excel/uat_date_boundaries.py`
- **分類**：📊 Excel / 對數
- **規模**：127 行 · 5711 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生閏年、月尾、財政年度交界同跨年交易日期，配合預期會計期間供測試。

> **程式碼內註解（Docstring）**：
> 月尾年尾日期邊界資料集 (covers n300_py_020)
> 
> 產生閏年、月尾、財政年度交界同跨年交易日期，配合預期會計期間供測試。
> 
> Input :
>     --from-year  開始年份（預設 2026）
>     --years      幾多年（預設 2）
>     --fy-start   財政年度開始月份（1 至 12）（預設 4）
> Output:
>     UAT_Dates.xlsx，每個日期附類型、財政年度同會計期間
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_date_boundaries.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--from-year` | `2026` | 開始年份 |
| `--years` | `2` | 幾多年 |
| `--fy-start` | `4` | 財政年度開始月份（1 至 12） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 114 行）

## 執行方式
```powershell
python store/excel/uat_date_boundaries.py --from-year <值> --years <值>
```

---

## 決策表轉測試個案

- **檔案路徑**：`store/excel/uat_decision_table.py`
- **分類**：📊 Excel / 對數
- **規模**：248 行 · 11500 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取條件同動作決策表，每條規則變一個個案，並檢查有冇重複、矛盾或者漏咗嘅條件組合。

> **程式碼內註解（Docstring）**：
> 決策表轉測試個案 (covers n300_py_005)
> 
> 讀取條件同動作決策表，每條規則變一個個案，並檢查有冇重複、矛盾或者漏咗嘅條件組合。
> 
> Input :
>     --table      決策表，條件欄名以 C: 開頭，動作欄名以 A: 開頭，- 代表任何值（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Decision.xlsx，工作表：Cases、Problems（重複、矛盾、漏咗嘅組合）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_decision_table.py --table table.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--table`，必須）
- 條件欄名以 C: 開頭、動作欄名以 A: 開頭；- 代表任何值

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| C:…… | 必填 | - |
| A:…… | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 C:……=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `itertools`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--table` | `-` | 決策表，條件欄名以 C: 開頭，動作欄名以 A: 開頭，- 代表任何值（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 115 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 128 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 140 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 180 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 186 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def run(a)`（第 202 行）
- 函式 `def main()`（第 232 行）

## 執行方式
```powershell
python store/excel/uat_decision_table.py --table <值> --map <值>
```

---

## UAT 開始準則 (Entry Criteria) 檢查

- **檔案路徑**：`store/excel/uat_entry_criteria.py`
- **分類**：📊 Excel / 對數
- **規模**：214 行 · 10594 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查環境、資料、帳戶、個案同培訓項目，計算準備程度並列出阻塞項目。

> **程式碼內註解（Docstring）**：
> UAT 開始準則 (Entry Criteria) 檢查 (covers n300_py_108)
> 
> 檢查環境、資料、帳戶、個案同培訓項目，計算準備程度並列出阻塞項目。
> 
> Input :
>     --checklist  準備清單，欄位：Area（環境、資料、帳戶、個案、培訓）、Item、Status，可加 Owner、Due、Mandatory（必填）
>     --start      UAT 開始日（留空就係今日）
>     --done       視為完成（預設 Done;Completed;Ready;完成;已完成）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Entry_Criteria.xlsx，工作表：Readiness、Blockers
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_entry_criteria.py --checklist checklist.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--checklist`，必須）
- 準備清單，欄位：Area（環境、資料、帳戶、個案、培訓）、Item、Status，可加 Owner、Due、Mandatory

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Area | 必填 | - |
| Item | 必填 | - |
| Status | 必填 | 狀態 |
| Owner | 可選 | 負責人、Assignee |
| Due | 可選 | - |
| Mandatory | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Area=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--checklist` | `-` | 準備清單，欄位：Area（環境、資料、帳戶、個案、培訓）、Item、Status，可加 Owner、Due、Mandatory（必填） |
| `--start` | `-` | UAT 開始日（留空就係今日） |
| `--done` | `Done;Completed;Ready;完成;已完成` | 視為完成 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def day(series)`（第 104 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 117 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 134 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 196 行）

## 執行方式
```powershell
python store/excel/uat_entry_criteria.py --checklist <值> --start <值>
```

---

## UAT 完成準則 (Exit Criteria) 評估

- **檔案路徑**：`store/excel/uat_exit_criteria.py`
- **分類**：📊 Excel / 對數
- **規模**：247 行 · 12686 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按設定門檻檢查執行率、通過率同嚴重缺陷，逐項顯示符合或未符合同證據位置。

> **程式碼內註解（Docstring）**：
> UAT 完成準則 (Exit Criteria) 評估 (covers n300_py_107)
> 
> 按設定門檻檢查執行率、通過率同嚴重缺陷，逐項顯示符合或未符合同證據位置。
> 
> Input :
>     --cases      執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status（必填）
>     --min-exec   最低執行率（百分比）（預設 100）
>     --min-pass   最低通過率（通過 ÷ 已執行，百分比）（預設 95）
>     --max-critical 最多幾多張未關閉 Critical（預設 0）
>     --max-high   最多幾多張未關閉 High（預設 0）
>     --max-medium 最多幾多張未關閉 Medium（預設 10）
>     --must       必須全部通過嘅優先級（預設 P1;Must;必測;High）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Exit_Criteria.xlsx，工作表：Criteria、Open Items、By Module
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_exit_criteria.py --cases cases.xlsx --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Priority | 可選 | 優先級、優先次序 |
| Module | 可選 | 模組、功能模組 |
| Evidence | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Severity、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status（必填） |
| `--min-exec` | `100` | 最低執行率（百分比） |
| `--min-pass` | `95` | 最低通過率（通過 ÷ 已執行，百分比） |
| `--max-critical` | `0` | 最多幾多張未關閉 Critical |
| `--max-high` | `0` | 最多幾多張未關閉 High |
| `--max-medium` | `10` | 最多幾多張未關閉 Medium |
| `--must` | `P1;Must;必測;High` | 必須全部通過嘅優先級 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 48 行）
- 函式 `def txt(v)`（第 53 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 62 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 105 行）
- 函式 `def many(v)`（第 109 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 114 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 126 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def verdict(v)`（第 166 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def is_closed(v)`（第 178 行）
- 函式 `def severity(v)`（第 182 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def run(a)`（第 191 行）
- 函式 `def main()`（第 224 行）

## 執行方式
```powershell
python store/excel/uat_exit_criteria.py --cases <值> --defects <值>
```

---

## UAT 供應商主檔假資料產生器

- **檔案路徑**：`store/excel/uat_fake_vendors.py`
- **分類**：📊 Excel / 對數
- **規模**：114 行 · 5438 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生指定數量嘅虛構供應商，包括編號、名稱、付款條款、幣別同明顯屬測試用嘅戶口號碼，可設固定種子重現。

> **程式碼內註解（Docstring）**：
> UAT 供應商主檔假資料產生器 (covers n300_py_016)
> 
> 產生指定數量嘅虛構供應商，包括編號、名稱、付款條款、幣別同明顯屬測試用嘅戶口號碼，可設固定種子重現。
> 
> Input :
>     --count      要產生幾多個供應商（預設 50）
>     --seed       隨機種子，同一個數字會產生同一批資料（預設 1）
>     --prefix     供應商編號字首（預設 TESTV）
> Output:
>     UAT_Vendors.xlsx，全部名稱有 TEST 字眼，電郵用 example.com，戶口以 000 開頭
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_fake_vendors.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--count` | `50` | 要產生幾多個供應商 |
| `--seed` | `1` | 隨機種子，同一個數字會產生同一批資料 |
| `--prefix` | `TESTV` | 供應商編號字首 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 101 行）

## 執行方式
```powershell
python store/excel/uat_fake_vendors.py --count <值> --seed <值>
```

---

## 個案反覆結果 (Flaky) 偵測

- **檔案路徑**：`store/excel/uat_flaky_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：210 行 · 10017 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出相同版本下時而通過時而失敗嘅個案，列出結果次序、環境同測試員。

> **程式碼內註解（Docstring）**：
> 個案反覆結果 (Flaky) 偵測 (covers n300_py_040)
> 
> 搵出相同版本下時而通過時而失敗嘅個案，列出結果次序、環境同測試員。
> 
> Input :
>     --log        執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester（必填）
>     --passed     當作通過（預設 Pass;Passed;通過）
>     --failed     當作失敗（預設 Fail;Failed;失敗）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Flaky.xlsx，列出同一版本下結果反覆嘅個案同次序
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_flaky_cases.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 必填 | 日期 |
| Version | 可選 | 版本 |
| Environment | 可選 | - |
| Tester | 可選 | 測試員、Tested By |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 執行紀錄表，欄位：Case ID、Result、Date，可加 Version、Environment、Tester（必填） |
| `--passed` | `Pass;Passed;通過` | 當作通過 |
| `--failed` | `Fail;Failed;失敗` | 當作失敗 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def day(series)`（第 104 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 117 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 134 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_flaky_cases.py --log <值> --passed <值>
```

---

## 多幣別測試交易與預期本位幣金額

- **檔案路徑**：`store/excel/uat_fx_expected.py`
- **分類**：📊 Excel / 對數
- **規模**：195 行 · 9791 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生不同幣別同小數位嘅交易，按指定匯率計出預期本位幣金額，方便核對系統捨入。

> **程式碼內註解（Docstring）**：
> 多幣別測試交易與預期本位幣金額 (covers n300_py_019)
> 
> 產生不同幣別同小數位嘅交易，按指定匯率計出預期本位幣金額，方便核對系統捨入。
> 
> Input :
>     --rates      匯率表，欄位：Currency、Rate（1 外幣等於幾多本位幣），可加 Decimals（外幣小數位）（必填）
>     --count      每種貨幣幾多筆（預設 5）
>     --home       本位幣（預設 HKD）
>     --seed       隨機種子（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_FX_Expected.xlsx，有四捨五入同銀行家捨入兩個預期金額
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_fx_expected.py --rates rates.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--rates`，必須）
- 匯率表，欄位：Currency、Rate（1 外幣等於幾多本位幣），可加 Decimals（外幣小數位）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Currency | 必填 | 幣別、貨幣 |
| Rate | 必填 | - |
| Decimals | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Currency=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--rates` | `-` | 匯率表，欄位：Currency、Rate（1 外幣等於幾多本位幣），可加 Decimals（外幣小數位）（必填） |
| `--count` | `5` | 每種貨幣幾多筆 |
| `--home` | `HKD` | 本位幣 |
| `--seed` | `1` | 隨機種子 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 114 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 154 行）
- 函式 `def main()`（第 176 行）

## 執行方式
```powershell
python store/excel/uat_fx_expected.py --rates <值> --count <值>
```

---

## 測試結果與系統操作紀錄時間配對

- **檔案路徑**：`store/excel/uat_match_system_log.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 10546 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將測試執行時間同系統操作紀錄按用戶及時間窗配對，搵出每個個案對應交易編號。

> **程式碼內註解（Docstring）**：
> 測試結果與系統操作紀錄時間配對 (covers n300_py_044)
> 
> 將測試執行時間同系統操作紀錄按用戶及時間窗配對，搵出每個個案對應交易編號。
> 
> Input :
>     --tests      測試執行表，欄位：Case ID、User、Start，可加 End（必填）
>     --system     系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action（必填）
>     --window     結束後再容許幾多分鐘；冇 End 就由 Start 起計（預設 5）
>     --shift      系統時間要加幾多小時先等於測試員時間（預設 0）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Log_Match.xlsx，工作表：Matches、Cases Without Log、Unmatched Log
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_match_system_log.py --tests tests.xlsx --system system.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tests`，必須）
- 測試執行表，欄位：Case ID、User、Start，可加 End

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| User | 必填 | 用戶、使用者 |
| Start | 必填 | - |
| End | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--system`，必須）
- 系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Txn | 必填 | - |
| Action | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tests` | `-` | 測試執行表，欄位：Case ID、User、Start，可加 End（必填） |
| `--system` | `-` | 系統操作紀錄匯出檔，欄位：User、Time、Txn，可加 Action（必填） |
| `--window` | `5` | 結束後再容許幾多分鐘；冇 End 就由 Start 起計 |
| `--shift` | `0` | 系統時間要加幾多小時先等於測試員時間 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def day(series)`（第 106 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 192 行）

## 執行方式
```powershell
python store/excel/uat_match_system_log.py --tests <值> --system <值>
```

---

## 測試執行紀錄由 CSV 匯入主表

- **檔案路徑**：`store/excel/uat_merge_results.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 10197 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
收集各測試員交回嘅結果檔，按個案同輪次更新主表，有衝突就列出而唔會直接覆蓋。

> **程式碼內註解（Docstring）**：
> 測試執行紀錄由 CSV 匯入主表 (covers n300_py_038)
> 
> 收集各測試員交回嘅結果檔，按個案同輪次更新主表，有衝突就列出而唔會直接覆蓋。
> 
> Input :
>     --master     個案主表，欄位：Case ID、Round、Result，可加 Tester、Actual、Date（必填）
>     --folder     測試員交回嘅結果檔資料夾（Excel / CSV，欄位同主表一樣）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Results_Merged.xlsx，工作表：Master、Updates、Conflicts、Unknown；有衝突就唔會更新
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_merge_results.py --master master.xlsx --folder folder
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Round | 必填 | 輪次、Cycle |
| Result | 必填 | 結果、測試結果 |
| Tester | 可選 | 測試員、Tested By |
| Actual | 可選 | 實際結果、Actual Result |
| Date | 可選 | 日期 |

**2. 每個檔案嘅第一張工作表（名稱任意）**（參數 `--folder`，必須）
- 測試員交回嘅結果檔資料夾

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Round | 必填 | 輪次、Cycle |
| Result | 必填 | 結果、測試結果 |
| Tester | 可選 | 測試員、Tested By |
| Actual | 可選 | 實際結果、Actual Result |
| Date | 可選 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--master` | `-` | 個案主表，欄位：Case ID、Round、Result，可加 Tester、Actual、Date（必填） |
| `--folder` | `-` | 測試員交回嘅結果檔資料夾（Excel / CSV，欄位同主表一樣）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 98 行）
- 函式 `def out_path(out, src, name)`（第 109 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 121 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 161 行）
- 函式 `def main()`（第 194 行）

## 執行方式
```powershell
python store/excel/uat_merge_results.py --master <值> --folder <值>
```

---

## Pairwise 組合測試個案產生器

- **檔案路徑**：`store/excel/uat_pairwise_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：200 行 · 9331 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入各參數可選值（幣別、付款方式、稅碼、角色），用兩兩組合縮減個案數量，並列出已覆蓋組合。

> **程式碼內註解（Docstring）**：
> Pairwise 組合測試個案產生器 (covers n300_py_003)
> 
> 輸入各參數可選值（幣別、付款方式、稅碼、角色），用兩兩組合縮減個案數量，並列出已覆蓋組合。
> 
> Input :
>     --params     參數表，每欄係一個參數，欄入面逐行列出可選值（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Pairwise.xlsx，工作表：Cases、Covered Pairs
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_pairwise_cases.py --params params.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--params`，必須）
- 每欄＝一個參數，第 1 列係參數名，下面逐行列可選值

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `itertools`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--params` | `-` | 參數表，每欄係一個參數，欄入面逐行列出可選值（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def out_path(out, src, name)`（第 103 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 115 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 155 行）
- 函式 `def main()`（第 184 行）

## 執行方式
```powershell
python store/excel/uat_pairwise_cases.py --params <值> --map <值>
```

---

## 風險為本測試優先次序計算

- **檔案路徑**：`store/excel/uat_risk_priority.py`
- **分類**：📊 Excel / 對數
- **規模**：209 行 · 9887 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用影響程度乘發生機會再加改動頻率計分，將個案分成必測、應測、可延後三級。

> **程式碼內註解（Docstring）**：
> 風險為本測試優先次序計算 (covers n300_py_009)
> 
> 用影響程度乘發生機會再加改動頻率計分，將個案分成必測、應測、可延後三級。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title（必填）
>     --must       必測分數下限（0 至 100）（預設 60）
>     --should     應測分數下限（預設 30）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Risk_Priority.xlsx，按分數排序並分必測、應測、可延後
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_risk_priority.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Change | 可選 | - |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Impact、Likelihood（1 至 5），可加 Change（1 至 5）、Module、Title（必填） |
| `--must` | `60` | 必測分數下限（0 至 100） |
| `--should` | `30` | 應測分數下限 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 191 行）

## 執行方式
```powershell
python store/excel/uat_risk_priority.py --cases <值> --must <值>
```

---

## UAT 風險與問題登記分析

- **檔案路徑**：`store/excel/uat_risk_register.py`
- **分類**：📊 Excel / 對數
- **規模**：231 行 · 11306 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
計算風險分數、逾期跟進同冇負責人項目，輸出十大風險同本週改動。

> **程式碼內註解（Docstring）**：
> UAT 風險與問題登記分析 (covers n300_py_114)
> 
> 計算風險分數、逾期跟進同冇負責人項目，輸出十大風險同本週改動。
> 
> Input :
>     --register   風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填）
>     --asof       計至邊日（留空就係今日）
>     --top        列出最高幾多項（預設 10）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Risks.xlsx，工作表：Top、Action Needed、Updated This Week、Heatmap
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_risk_register.py --register register.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--register`，必須）
- 風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Description | 必填 | 描述、內容、說明 |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Owner | 可選 | 負責人、Assignee |
| Due Date | 可選 | 到期日 |
| Status | 可選 | 狀態 |
| Updated | 可選 | - |
| Type | 可選 | 類型 |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--register` | `-` | 風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填） |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--top` | `10` | 列出最高幾多項 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 119 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 132 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 144 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def is_closed(v)`（第 184 行）
- 函式 `def run(a)`（第 188 行）
- 函式 `def main()`（第 213 行）

## 執行方式
```powershell
python store/excel/uat_risk_register.py --register <值> --asof <值>
```

---

## 多輪 UAT 結果比較報告

- **檔案路徑**：`store/excel/uat_rounds_compare.py`
- **分類**：📊 Excel / 對數
- **規模**：211 行 · 9944 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
並排比較每輪通過、失敗、阻塞同未執行數量，標示由通過變失敗嘅回歸個案。

> **程式碼內註解（Docstring）**：
> 多輪 UAT 結果比較報告 (covers n300_py_110)
> 
> 並排比較每輪通過、失敗、阻塞同未執行數量，標示由通過變失敗嘅回歸個案。
> 
> Input :
>     --log        各輪結果表，欄位：Case ID、Round、Result，可加 Module（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Rounds.xlsx，工作表：Summary、Regression（由通過變失敗）、Matrix
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rounds_compare.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 各輪結果表，欄位：Case ID、Round、Result，可加 Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Round | 必填 | 輪次、Cycle |
| Result | 必填 | 結果、測試結果 |
| Module | 可選 | 模組、功能模組 |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 各輪結果表，欄位：Case ID、Round、Result，可加 Module（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 114 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def verdict(v)`（第 154 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def run(a)`（第 166 行）
- 函式 `def main()`（第 195 行）

## 執行方式
```powershell
python store/excel/uat_rounds_compare.py --log <值> --map <值>
```

---

## 由欄位規格表自動產生合規測試列

- **檔案路徑**：`store/excel/uat_rows_from_spec.py`
- **分類**：📊 Excel / 對數
- **規模**：246 行 · 11675 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取欄位名稱、類型、長度、必填同可選值，產生符合規格嘅匯入檔，並核對每列都通過規則。

> **程式碼內註解（Docstring）**：
> 由欄位規格表自動產生合規測試列 (covers n300_py_022)
> 
> 讀取欄位名稱、類型、長度、必填同可選值，產生符合規格嘅匯入檔，並核對每列都通過規則。
> 
> Input :
>     --spec       欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填）
>     --count      產生幾多列（預設 20）
>     --seed       隨機種子（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Rows.xlsx 工作表 Data，可以直接當匯入檔；產生後會按規格再驗證一次
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rows_from_spec.py --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Min | 可選 | - |
| Max | 可選 | - |
| MaxLen | 可選 | - |
| Required | 可選 | - |
| Values | 可選 | - |
| Unique | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--spec` | `-` | 欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填） |
| `--count` | `20` | 產生幾多列 |
| `--seed` | `1` | 隨機種子 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 102 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 117 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 130 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 135 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 147 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 187 行）
- 函式 `def main()`（第 228 行）

## 執行方式
```powershell
python store/excel/uat_rows_from_spec.py --spec <值> --count <值>
```

---

## 需求追蹤矩陣 (RTM) 覆蓋率檢查

- **檔案路徑**：`store/excel/uat_rtm_coverage.py`
- **分類**：📊 Excel / 對數
- **規模**：196 行 · 9405 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用需求編號對返測試個案，列出未有個案覆蓋嘅需求、冇對應需求嘅孤兒個案同每個模組覆蓋率。

> **程式碼內註解（Docstring）**：
> 需求追蹤矩陣 (RTM) 覆蓋率檢查 (covers n300_py_002)
> 
> 用需求編號對返測試個案，列出未有個案覆蓋嘅需求、冇對應需求嘅孤兒個案同每個模組覆蓋率。
> 
> Input :
>     --req        需求表，欄位：ID，可加 Description、Module（必填）
>     --cases      個案表，欄位：Case ID、Requirement ID（多個用 ; 分隔）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_RTM.xlsx，工作表：Summary、Matrix、Orphan Cases
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rtm_coverage.py --req req.xlsx --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--req`，必須）
- 需求表，欄位：ID，可加 Description、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Description | 可選 | 描述、內容、說明 |
| Module | 可選 | 模組、功能模組 |

**2. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Requirement ID（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Requirement ID | 必填 | 需求編號、Req ID |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--req` | `-` | 需求表，欄位：ID，可加 Description、Module（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID、Requirement ID（多個用 ; 分隔）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 179 行）

## 執行方式
```powershell
python store/excel/uat_rtm_coverage.py --req <值> --cases <值>
```

---

## UAT 排程依賴次序計算

- **檔案路徑**：`store/excel/uat_schedule_order.py`
- **分類**：📊 Excel / 對數
- **規模**：216 行 · 9729 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按個案前置依賴計出執行次序同可平行執行批次，發現循環依賴時列出涉及個案。

> **程式碼內註解（Docstring）**：
> UAT 排程依賴次序計算 (covers n300_py_011)
> 
> 按個案前置依賴計出執行次序同可平行執行批次，發現循環依賴時列出涉及個案。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Depends On（多個用 ; 分隔），可加 Hours、Title（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Schedule.xlsx，工作表：Order（執行批次）、Batches
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_schedule_order.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Depends On（多個用 ; 分隔），可加 Hours、Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Depends On | 必填 | - |
| Hours | 可選 | 時數、工時 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `graphlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Depends On（多個用 ; 分隔），可加 Hours、Title（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 98 行）
- 函式 `def num(series)`（第 102 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 117 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 134 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 174 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/excel/uat_schedule_order.py --cases <值> --map <值>
```

---

## 相似測試個案偵測與合併建議

- **檔案路徑**：`store/excel/uat_similar_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：193 行 · 9187 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較步驟同預期結果文字相似度，列出可能重複嘅個案配對同相似分數，由人決定合併。

> **程式碼內註解（Docstring）**：
> 相似測試個案偵測與合併建議 (covers n300_py_008)
> 
> 比較步驟同預期結果文字相似度，列出可能重複嘅個案配對同相似分數，由人決定合併。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Steps、Expected，可加 Title（必填）
>     --threshold  相似度門檻，0 至 1（預設 0.85）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Similar_Cases.xlsx，列出相似配對、分數同建議，唔會自動合併
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_similar_cases.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Steps、Expected，可加 Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Steps | 必填 | 步驟、測試步驟 |
| Expected | 必填 | 預期結果、Expected Result |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `itertools`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Steps、Expected，可加 Title（必填） |
| `--threshold` | `0.85` | 相似度門檻，0 至 1 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 100 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 112 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 152 行）
- 函式 `def main()`（第 176 行）

## 執行方式
```powershell
python store/excel/uat_similar_cases.py --cases <值> --threshold <值>
```

---

## 特殊字元與中英混合文字測試包

- **檔案路徑**：`store/excel/uat_special_text.py`
- **分類**：📊 Excel / 對數
- **規模**：113 行 · 5800 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生繁簡中文、全形半形、表情符號、引號、換行同超長文字，用嚟測試畫面同匯入檔處理。

> **程式碼內註解（Docstring）**：
> 特殊字元與中英混合文字測試包 (covers n300_py_021)
> 
> 產生繁簡中文、全形半形、表情符號、引號、換行同超長文字，用嚟測試畫面同匯入檔處理。
> 
> Input :
>     --field      要測試嘅欄位名稱（可留空）
>     --max        欄位最長字數（預設 50）
> Output:
>     UAT_Special_Text.xlsx 同 UAT_Special_Text.csv，每列有測試文字、Unicode 編碼同檢查重點
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_special_text.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `open(..., mode='w/a')` 寫入文字/檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--field` | `-` | 要測試嘅欄位名稱（可留空） |
| `--max` | `50` | 欄位最長字數 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def out_path(out, src, name)`（第 32 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 44 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 84 行）
- 函式 `def main()`（第 101 行）

## 執行方式
```powershell
python store/excel/uat_special_text.py --field <值> --max <值>
```

---

## 狀態流程轉換個案產生器

- **檔案路徑**：`store/excel/uat_state_cases.py`
- **分類**：📊 Excel / 對數
- **規模**：201 行 · 10042 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入單據狀態轉換表（草稿、待批、已批、已過帳、已取消），產生合法路徑同應該被拒絕嘅非法轉換個案。

> **程式碼內註解（Docstring）**：
> 狀態流程轉換個案產生器 (covers n300_py_006)
> 
> 輸入單據狀態轉換表（草稿、待批、已批、已過帳、已取消），產生合法路徑同應該被拒絕嘅非法轉換個案。
> 
> Input :
>     --flow       狀態轉換表，欄位：From、To，可加 Action、Role（必填）
>     --start      起始狀態（留空就用冇其他狀態會去到嘅狀態）
>     --max-paths  最多列出幾多條完整路徑（預設 200）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_States.xlsx，工作表：Transitions、Paths、Problems
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_state_cases.py --flow flow.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--flow`，必須）
- 狀態轉換表，欄位：From、To，可加 Action、Role

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From | 必填 | - |
| To | 必填 | - |
| Action | 可選 | - |
| Role | 可選 | 角色 |

**唔同名點算**：欄名唔同：填 --map，例如 From=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--flow` | `-` | 狀態轉換表，欄位：From、To，可加 Action、Role（必填） |
| `--start` | `-` | 起始狀態（留空就用冇其他狀態會去到嘅狀態） |
| `--max-paths` | `200` | 最多列出幾多條完整路徑 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 99 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 111 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 151 行）
- 函式 `def main()`（第 183 行）

## 執行方式
```powershell
python store/excel/uat_state_cases.py --flow <值> --start <值>
```

---

## 用戶回饋問卷結果分析

- **檔案路徑**：`store/excel/uat_survey_analysis.py`
- **分類**：📊 Excel / 對數
- **規模**：219 行 · 10867 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整理 UAT 問卷評分同文字意見，按模組計平均分、低分原因同未回覆人員。

> **程式碼內註解（Docstring）**：
> 用戶回饋問卷結果分析 (covers n300_py_117)
> 
> 整理 UAT 問卷評分同文字意見，按模組計平均分、低分原因同未回覆人員。
> 
> Input :
>     --answers    問卷答案表，欄位：Name、Module、Score，可加 Comment、Question（必填）
>     --people     應回覆名單，欄位：Name，可加 Department
>     --low        幾多分或以下當低分（預設 2）
>     --max        滿分（預設 5）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Survey.xlsx，工作表：By Module、By Question、Low Scores、Comments、No Reply
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_survey_analysis.py --answers answers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--answers`，必須）
- 問卷答案表，欄位：Name、Module、Score，可加 Comment、Question

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Module | 必填 | 模組、功能模組 |
| Score | 必填 | - |
| Comment | 可選 | - |
| Question | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--people`，可選）
- 應回覆名單，欄位：Name，可加 Department

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| Department | 可選 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Name=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--answers` | `-` | 問卷答案表，欄位：Name、Module、Score，可加 Comment、Question（必填） |
| `--people` | `-` | 應回覆名單，欄位：Name，可加 Department |
| `--low` | `2` | 幾多分或以下當低分 |
| `--max` | `5` | 滿分 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 200 行）

## 執行方式
```powershell
python store/excel/uat_survey_analysis.py --answers <值> --people <值>
```

---

## 執行時間超出估時分析

- **檔案路徑**：`store/excel/uat_time_overrun.py`
- **分類**：📊 Excel / 對數
- **規模**：207 行 · 9908 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較每個個案估時同實際時間，列出最常超時嘅模組，協助調整下一輪排程。

> **程式碼內註解（Docstring）**：
> 執行時間超出估時分析 (covers n300_py_039)
> 
> 比較每個個案估時同實際時間，列出最常超時嘅模組，協助調整下一輪排程。
> 
> Input :
>     --log        執行紀錄表，欄位：Case ID、Estimate、Actual Hours，可加 Module、Tester（必填）
>     --over       超出百分之幾先標示（預設 20）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Time_Overrun.xlsx，工作表：By Module、By Tester、Cases、Suggested（下輪建議時數）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_time_overrun.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 執行紀錄表，欄位：Case ID、Estimate、Actual Hours，可加 Module、Tester

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Estimate | 必填 | - |
| Actual Hours | 必填 | - |
| Module | 可選 | 模組、功能模組 |
| Tester | 可選 | 測試員、Tested By |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 執行紀錄表，欄位：Case ID、Estimate、Actual Hours，可加 Module、Tester（必填） |
| `--over` | `20` | 超出百分之幾先標示 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 170 行）
- 函式 `def main()`（第 190 行）

## 執行方式
```powershell
python store/excel/uat_time_overrun.py --log <值> --over <值>
```

---

## UAT 銷售與採購交易鏈資料產生器

- **檔案路徑**：`store/excel/uat_transaction_chain.py`
- **分類**：📊 Excel / 對數
- **規模**：128 行 · 6690 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生互相對得上嘅報價、訂單、送貨同發票資料，並可加入部分送貨、多次開單等情況。

> **程式碼內註解（Docstring）**：
> UAT 銷售與採購交易鏈資料產生器 (covers n300_py_017)
> 
> 產生互相對得上嘅報價、訂單、送貨同發票資料，並可加入部分送貨、多次開單等情況。
> 
> Input :
>     --count      銷售鏈數量（預設 20）
>     --side       sales 係銷售鏈，purchase 係採購鏈（預設 sales）
>     --seed       隨機種子（預設 1）
>     --start      第一張單日期（預設 2026-01-05）
> Output:
>     UAT_Chain.xlsx，工作表：Quotes、Orders、Deliveries、Invoices、Check；包括分批送貨、部分開單同取消
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_transaction_chain.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--count` | `20` | 銷售鏈數量 |
| `--side` | `sales` | sales 係銷售鏈，purchase 係採購鏈 |
| `--seed` | `1` | 隨機種子 |
| `--start` | `2026-01-05` | 第一張單日期 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def out_path(out, src, name)`（第 35 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 47 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 87 行）
- 函式 `def main()`（第 114 行）

## 執行方式
```powershell
python store/excel/uat_transaction_chain.py --count <值> --side <值>
```

---

## 銀行月結單 PDF 自動提取交易轉 Excel

- **檔案路徑**：`store/invoice_pdf/bank_statement_pdf_to_excel.py`
- **分類**：🧾 發票 / PDF
- **規模**：180 行 · 7306 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 pdfplumber 讀取銀行 e-Statement PDF，提取日期、摘要、存入、支出、結餘，並匯出乾淨 Excel 方便直接做 Bank Recon。

> **程式碼內註解（Docstring）**：
> 銀行月結單 PDF 自動提取交易轉 Excel (covers idea_bank_recon_pdf)
> 
> Input : a text-based bank e-Statement PDF (not a scanned image).
> 
> Reads the statement with pdfplumber and
> pulls out Date, Description, Deposit, Withdrawal, Balance.
> 
> How lines are read (works for most HK bank layouts):
>   * a transaction line starts with a date: 05/12/2026, 05-12-2026,
>     05 Dec 2026, 05DEC2026, 05 Dec (year taken from --year) or 2026-12-05
>   * the last 2-3 numbers on the line are amounts; the LAST one is the balance
>   * lines without a date are added to the previous description
>   * deposit vs withdrawal is decided from the change in balance
>     (more reliable than column positions); if a line has no balance the
>     single amount is put under "Amount (check)" for you to place
>   * "B/F", "Balance brought forward" lines set the opening balance
> Each row is checked: previous balance + deposit - withdrawal = balance.
> Rows that do not agree are coloured red in the "Check" column.
> 
> Output: <pdf name>.xlsx with sheet "Transactions" (+ "Raw lines" for audit trail)
> 
> Example
>     python bank_statement_pdf_to_excel.py --pdf HSBC_202612.pdf --year 2026
>     python bank_statement_pdf_to_excel.py --pdf stmt.pdf --password 1234 --mmdd   (US date order)
> 
> Dependencies: pdfplumber, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 文字版銀行月結單 PDF（掃描件唔得）

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pdfplumber.open()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pdfplumber` — 提取 PDF 表格與文字
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | - |
| `--password` | `None` | - |
| `--year` | `-` | year for dates like '05 Dec' |
| `--mmdd` | `-` | dates are MM/DD/YYYY (default DD/MM/YYYY) |
| `--opening-balance` | `None` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 52 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def parse_date(text, year, mmdd)`（第 57 行）
- 函式 `def to_num(s)`（第 74 行）
- 函式 `def read_lines(pdf_path, password)`（第 84 行）
- 函式 `def main()`（第 92 行）

## 執行方式
```powershell
python store/invoice_pdf/bank_statement_pdf_to_excel.py --pdf <值> --password <值>
```

---

## 重複發票 / 重複報銷自動偵測

- **檔案路徑**：`store/invoice_pdf/duplicate_invoices.py`
- **分類**：🧾 發票 / PDF
- **規模**：128 行 · 5448 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查 AP / 報銷表格入面有冇「相同發票號碼」或「相同供應商 + 同金額 + 同日期」嘅疑似重複入帳項目。

> **程式碼內註解（Docstring）**：
> Possible duplicate AP invoices / expense claims (covers idea_dup_check).
> 
> Two tests:
>   1. same vendor + same invoice number   (spaces, "-", "/", "." and case ignored)
>   2. same vendor + same date + same amount (2 dp)
> Optional --near-days N: also flags same vendor + same amount within N days
> (catches an invoice keyed twice with a typo in the date).
> 
> Input : AP ledger / expense claim list (Excel or CSV)
> Output: Excel with "Suspects" (every suspect row, grouped, with the rule and
>         a group number) and "All" (all rows with a flag column).
> 
> Example
>     python duplicate_invoices.py --input ap_2026.xlsx
>     python duplicate_invoices.py --input claims.csv --vendor-col Claimant --inv-col "Receipt No" --near-days 3
> 
> Default columns: Vendor, Invoice, Date, Amount
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | `--vendor-col` |
| Invoice | 必填 | `--inv-col` |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `sus.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--vendor-col` | `Vendor` | - |
| `--inv-col` | `Invoice` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--near-days` | `0` | - |
| `--dayfirst` | `-` | - |
| `--out` | `Duplicate_Invoices.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def norm(s)`（第 37 行）
- 函式 `def main()`（第 42 行）

## 執行方式
```powershell
python store/invoice_pdf/duplicate_invoices.py --input <值> --sheet <值>
```

---

## 圖片 / 單據相轉 PDF

- **檔案路徑**：`store/invoice_pdf/images_to_pdf.py`
- **分類**：🧾 發票 / PDF
- **規模**：106 行 · 4076 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 JPG / PNG 單據相合併成一份 A4 PDF，自動轉正手機相。

> **程式碼內註解（Docstring）**：
> 圖片 / 單據相轉 PDF
> 
> 輸入：--files 圖片檔名，用 ; 分隔；留空就用整個 --folder（預設 data_in）。支援 JPG、PNG、TIFF、BMP、WEBP。
> 輸出：Images.pdf，每張圖一頁 A4，橫相會自動用橫向頁。
> 注意：iPhone 嘅 HEIC 相要先轉成 JPG。
> 
> 例子
>     python images_to_pdf.py --folder receipts --out Receipts_Dec.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--files`，同其他來源揀一樣）
- 圖片檔，用 ; 分隔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- 圖片資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--files` | `-` | 圖片檔名，用 ; 分隔（留空 = 整個資料夾） |
| `--folder` | `data_in` | 資料夾 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 24 行）
- 函式 `def new_path(src, name, out)`（第 29 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def find_files(names, folder, exts)`（第 40 行） — --files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。
- 函式 `def a4_page(img)`（第 64 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/invoice_pdf/images_to_pdf.py --files <值> --folder <值>
```

---

## 發票 / 開支明細彙總報表

- **檔案路徑**：`store/invoice_pdf/invoice_csv_summary.py`
- **分類**：🧾 發票 / PDF
- **規模**：74 行 · 2624 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取發票或開支清單（CSV / Excel），按供應商 / 類別自動計出總額、筆數與佔比，輸出多工作表 Excel 摘要（含類別匯總與供應商匯總）。

> **程式碼內註解（Docstring）**：
> 發票 / 開支明細彙總報表
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | `--vendor` |
| Category | 必填 | `--cat` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `by_cat.to_excel()` 輸出報表或檔案
- `by_vendor.to_excel()` 輸出報表或檔案
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--vendor` | `Vendor` | - |
| `--cat` | `Category` | - |
| `--amount` | `Amount` | - |

## 程式結構
- 函式 `def main()`（第 16 行）

## 執行方式
```powershell
python store/invoice_pdf/invoice_csv_summary.py --file <值> --vendor <值>
```

---

## 發票 PDF 輸出內容核對

- **檔案路徑**：`store/invoice_pdf/invoice_pdf_verify.py`
- **分類**：🧾 發票 / PDF
- **規模**：256 行 · 12028 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由系統產生嘅 PDF 發票抽取編號、日期同總額，對返系統交易明細。

> **程式碼內註解（Docstring）**：
> 發票 PDF 輸出內容核對 (covers n300_py_087)
> 
> 由系統產生嘅 PDF 發票抽取編號、日期同總額，對返系統交易明細。
> 
> Input :
>     --folder     PDF 發票資料夾（必填）
>     --invoices   系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Invoice_PDF_Check.xlsx，工作表：Check、Unmatched PDF；只支援有文字嘅 PDF，掃描圖要先做 OCR
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python invoice_pdf_verify.py --folder folder --invoices invoices.xlsx
> 
> Dependencies: pandas, openpyxl, pypdf

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 發票資料夾

**2. 第一張工作表（名稱任意）**（參數 `--invoices`，必須）
- 系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Invoice | 必填 | 發票編號、Invoice No |
| Amount | 必填 | 金額 |
| Date | 可選 | 日期 |
| Customer | 可選 | 客戶 |

**唔同名點算**：欄名唔同：填 --map，例如 Invoice=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | PDF 發票資料夾（必填） |
| `--invoices` | `-` | 系統交易明細表，欄位：Invoice、Amount，可加 Date、Customer（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 115 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def files(folder)`（第 128 行）
- 函式 `def out_path(out, src, name)`（第 139 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 151 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 191 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 197 行）
- 函式 `def main()`（第 239 行）

## 執行方式
```powershell
python store/invoice_pdf/invoice_pdf_verify.py --folder <值> --invoices <值>
```

---

## 批量產生標準發票 / 收據 Word 檔

- **檔案路徑**：`store/invoice_pdf/invoice_receipt_generator.py`
- **分類**：🧾 發票 / PDF
- **規模**：187 行 · 7721 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取訂單表格自動生成含明細表格嘅正式收據文件。

> **程式碼內註解（Docstring）**：
> Generate invoices / receipts as Word files from an order table (covers py_doc_02).
> 
> Input : Excel/CSV, one row per line item:
>           Doc No, Date, Customer, Address, Description, Qty, Unit Price
>         (optional: Email, Due Date, Discount %).
>         Rows with the same Doc No become one document.
> Output: <out-dir>/<Doc No>_<Customer>.docx with
>           company block (edit COMPANY below), title INVOICE or RECEIPT,
>           customer / document details, a line-item table
>           (No., Description, Qty, Unit price, Amount), Subtotal, Discount,
>           Total, amount in words (English), payment / footer notes.
>         --pdf also saves a PDF if LibreOffice ("soffice") is installed;
>         otherwise use Word (or VBA mod_Batch_PDF) to convert.
> 
> Example
>     python invoice_receipt_generator.py --input orders_dec.xlsx --type invoice
>     python invoice_receipt_generator.py --input receipts.xlsx --type receipt --out-dir receipts
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 同一個 Doc No 嘅列會變成一張單

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Doc No | 必填 | `--doc-col` |
| Date | 必填 | - |
| Customer | 必填 | - |
| Description | 必填 | - |
| Qty | 必填 | - |
| Unit Price | 必填 | - |
| Address | 可選 | - |
| Due Date | 可選 | - |
| Discount % | 可選 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `shutil`, `subprocess`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--type` | `invoice` | - |
| `--doc-col` | `Doc No` | - |
| `--out-dir` | `invoices` | - |
| `--pdf` | `-` | also convert to PDF with LibreOffice if installed |

## 程式結構
- 函式 `def words(n)`（第 46 行）
- 函式 `def amount_in_words(x)`（第 61 行）
- 函式 `def num(v)`（第 69 行）
- 函式 `def money(x)`（第 74 行）
- 函式 `def build(doc_no, g, kind)`（第 78 行）
- 函式 `def main()`（第 149 行）

## 自動檢查注意點
- ⚠️ 會呼叫外部系統指令（`subprocess.run`）。

## 執行方式
```powershell
python store/invoice_pdf/invoice_receipt_generator.py --input <值> --type <值>
```

---

## 兩份 PDF 文字差異比較

- **檔案路徑**：`store/invoice_pdf/pdf_compare.py`
- **分類**：🧾 發票 / PDF
- **規模**：112 行 · 4299 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較新舊版本 PDF（例如合約、報告），列出新增、刪除及修改嘅文字。

> **程式碼內註解（Docstring）**：
> 兩份 PDF 文字差異比較
> 
> 輸入：--old 舊版 PDF、--new 新版 PDF（放喺 data_in）。
> 輸出：PDF_Compare.xlsx：類型、舊頁碼、舊文字、新頁碼、新文字。
> 注意：只比較文字，圖片、簽名同排版改動唔會顯示。
> 
> 例子
>     python pdf_compare.py --old contract_v1.pdf --new contract_v2.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--old`，必須）
- 舊版 PDF

**2. 唔係工作表**（參數 `--new`，必須）
- 新版 PDF

## 輸入與輸出
**讀取 / 輸入來源**：
- `pdfplumber.open()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pdfplumber` — 提取 PDF 表格與文字
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `difflib`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊版 PDF 檔名 |
| `--new` | `-` | 新版 PDF 檔名 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def new_path(src, name, out)`（第 33 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 44 行）
- 函式 `def write_sheet(ws, rows)`（第 57 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def read_lines(path)`（第 73 行）
- 函式 `def main()`（第 82 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_compare.py --old <值> --new <值>
```

---

## PDF 壓縮瘦身

- **檔案路徑**：`store/invoice_pdf/pdf_compress.py`
- **分類**：🧾 發票 / PDF
- **規模**：101 行 · 4051 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
縮細 PDF 內嘅大圖，方便電郵；文字同向量圖保持清晰。

> **程式碼內註解（Docstring）**：
> PDF 壓縮瘦身
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--quality JPG 質素（越低越細）；--max-px 圖片最長邊像素。
> 輸出：<檔名>_small.pdf；如果壓唔細就唔會輸出。原檔唔會改動。
> 注意：掃描文件壓縮後請放大檢查細字，重要正本請保留原檔。
> 
> 例子
>     python pdf_compress.py --pdf scans.pdf
>     python pdf_compress.py --pdf scans.pdf --quality 45 --max-px 1400
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_bytes()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--quality` | `60` | 圖片質素 20 至 95 |
| `--max-px` | `1800` | 圖片最長邊像素 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 25 行）
- 函式 `def new_path(src, name, out)`（第 30 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 41 行）
- 函式 `def main()`（第 54 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_compress.py --pdf <值> --quality <值>
```

---

## PDF 抽頁 / 刪頁 / 每 N 頁拆分

- **檔案路徑**：`store/invoice_pdf/pdf_extract_pages.py`
- **分類**：🧾 發票 / PDF
- **規模**：113 行 · 4259 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽出或刪走指定頁，或者每 N 頁拆成一份。

> **程式碼內註解（Docstring）**：
> PDF 抽頁 / 刪頁 / 每 N 頁拆分
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）。
>       --pages 頁碼，例如 1-3,5,8-（8- 即第 8 頁至最後），次序可以自訂。
>       --remove 刪走嗰啲頁，保留其餘。
>       --every N 唔理 --pages，每 N 頁拆成一份。
> 輸出：<檔名>_pages.pdf，或者 <檔名>_split 資料夾。原檔唔會改動。
> 
> 例子
>     python pdf_extract_pages.py --pdf report.pdf --pages 1-3,8-
>     python pdf_extract_pages.py --pdf report.pdf --pages 2 --remove
>     python pdf_extract_pages.py --pdf scans.pdf --every 2
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5,8- |
| `--remove` | `-` | 刪走以上頁碼，保留其餘 |
| `--every` | `-` | 每 N 頁拆成一份 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 43 行）
- 函式 `def parse_pages(spec, total)`（第 56 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_extract_pages.py --pdf <值> --pages <值>
```

---

## SQLite 全文搜尋 (FTS5) 單據索引庫

- **檔案路徑**：`store/invoice_pdf/pdf_fulltext_index.py`
- **分類**：🧾 發票 / PDF
- **規模**：121 行 · 5263 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將大量 PDF 發票文字存入 FTS5，秒級全文搜尋單據內容。

> **程式碼內註解（Docstring）**：
> SQLite 全文搜尋 FTS5 單據索引庫 (covers py2_db_08)
> 
> Two commands:
>   index   read every PDF in --folder (and sub-folders) with pypdf and store the
>           text of each page in an FTS5 table. Re-running only re-reads files that
>           are new or changed (size or modified time), and drops deleted files.
>   search  full-text search: words, "exact phrase", OR, NOT, prefix*  e.g.
>           "ABC Trading" AND invoice   |   provision NOT reversal   |   inv2026*
>           Chinese text is matched by character trigrams, so 2+ character words
>           work (e.g. 發票, 有限公司).
> 
> Input : --db index file (default doc_index.db), --folder of PDFs for "index";
>         a query for "search".
> Output: index: the .db file with tables files and pages_fts; a summary line.
>         search: file, page and a snippet with the hit in [brackets], best first;
>                 --csv saves the results.
> 
> Example
>     python pdf_fulltext_index.py index --folder D:\Invoices\2026
>     python pdf_fulltext_index.py search ""ABC Trading" AND 2026"
>     python pdf_fulltext_index.py search 撥備 --limit 50 --csv hits.csv
> 
> Dependencies: sqlite3 (standard library), pypdf

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 資料夾

**2. 唔係工作表**（參數 `--db`，可選）
- 索引檔，第一次用會自動建立

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--db` | `doc_index.db` | - |
| `query` | `-` | - |
| `--db` | `doc_index.db` | - |
| `--limit` | `20` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def connect(db)`（第 34 行）
- 函式 `def index(a)`（第 43 行）
- 函式 `def search(a)`（第 84 行）
- 函式 `def main()`（第 105 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_fulltext_index.py --folder <值> --db <值>
```

---

## PDF 資料夾清單（頁數 / 密碼 / 掃描檢查）

- **檔案路徑**：`store/invoice_pdf/pdf_info.py`
- **分類**：🧾 發票 / PDF
- **規模**：112 行 · 4431 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出資料夾內每份 PDF 嘅頁數、大小、有冇密碼及係咪掃描檔。

> **程式碼內註解（Docstring）**：
> PDF 資料夾清單（頁數 / 密碼 / 掃描檢查）
> 
> 輸入：--folder 資料夾（預設 data_in）。
> 輸出：PDF_List.xlsx：檔名、頁數、KB、狀態、紙張大小、標題。
>       「冇文字」即首 3 頁搵唔到文字，多數係掃描檔，要 OCR 先可以搜尋或轉 Excel。
> 
> 例子
>     python pdf_info.py --folder contracts
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- PDF 資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `data_in` | 資料夾 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def find_files(names, folder, exts)`（第 43 行） — --files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。
- 函式 `def write_sheet(ws, rows)`（第 63 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def main()`（第 79 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_info.py --folder <值> --out <值>
```

---

## PDF 合併（多份變一份）

- **檔案路徑**：`store/invoice_pdf/pdf_merge.py`
- **分類**：🧾 發票 / PDF
- **規模**：92 行 · 3428 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將多份 PDF 按次序合併，並為每份加書籤。

> **程式碼內註解（Docstring）**：
> PDF 合併（多份變一份）
> 
> 輸入：--files 按次序列出檔名，用 ; 分隔；留空就合併整個 --folder（預設 data_in）。
> 輸出：PDF_Merged.pdf，每份原檔都有書籤。
> 
> 例子
>     python pdf_merge.py --files "cover.pdf;report.pdf;appendix.pdf"
>     python pdf_merge.py --folder receipts --out Receipts_Dec.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--files`，同其他來源揀一樣）
- PDF 檔，用 ; 分隔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- PDF 資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--files` | `-` | 要合併嘅檔名，用 ; 分隔（留空 = 整個資料夾） |
| `--folder` | `data_in` | 資料夾 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 23 行）
- 函式 `def new_path(src, name, out)`（第 28 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 39 行）
- 函式 `def find_files(names, folder, exts)`（第 52 行） — --files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。
- 函式 `def main()`（第 72 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_merge.py --files <值> --folder <值>
```

---

## PDF 加密 / 解除密碼

- **檔案路徑**：`store/invoice_pdf/pdf_password.py`
- **分類**：🧾 發票 / PDF
- **規模**：92 行 · 3476 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 AES-256 加開啟密碼，或者用你已知嘅密碼解除加密。

> **程式碼內註解（Docstring）**：
> PDF 加密 / 解除密碼
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--password 密碼；--unlock 解除密碼（要知道原密碼，程式唔會破解）。
> 輸出：<檔名>_locked.pdf 或者 <檔名>_unlocked.pdf，原檔唔會改動。
> 注意：忘記密碼係冇得救返；密碼唔好同檔案放喺同一封電郵。
>       由工具箱介面執行時，密碼唔會存入「上次參數」。
> 
> 例子
>     python pdf_password.py --pdf payslip.pdf --password ********
>     python pdf_password.py --pdf statement.pdf --password ******** --unlock
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--password` | `-` | 密碼（唔會儲存） |
| `--unlock` | `-` | 解除密碼（留空 = 加密） |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 24 行）
- 函式 `def new_path(src, name, out)`（第 29 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 40 行）
- 函式 `def main()`（第 53 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`out.unlink`），請小心使用。

## 執行方式
```powershell
python store/invoice_pdf/pdf_password.py --pdf <值> --password <值>
```

---

## PDF 旋轉頁面

- **檔案路徑**：`store/invoice_pdf/pdf_rotate.py`
- **分類**：🧾 發票 / PDF
- **規模**：88 行 · 3112 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將全部或指定頁旋轉 90 / 180 / 270 度，並永久儲存方向。

> **程式碼內註解（Docstring）**：
> PDF 旋轉頁面
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--angle 順時針 90、180 或 270；--pages 留空即全部。
> 輸出：<檔名>_rotated.pdf，原檔唔會改動。
> 
> 例子
>     python pdf_rotate.py --pdf scan.pdf --angle 90 --pages 2,4
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--angle` | `90` | 順時針角度：90 / 180 / 270 |
| `--pages` | `-` | 頁碼，例如 1-3,5（留空 = 全部） |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 22 行）
- 函式 `def new_path(src, name, out)`（第 27 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 38 行）
- 函式 `def parse_pages(spec, total)`（第 51 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def main()`（第 68 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_rotate.py --pdf <值> --angle <值>
```

---

## PDF 按 Excel 頁碼表拆分

- **檔案路徑**：`store/invoice_pdf/pdf_split.py`
- **分類**：🧾 發票 / PDF
- **規模**：103 行 · 4077 bytes · 更新時間 `2026-12-20 05:40`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Workspace 工作區發佈嘅自訂會計腳本。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. Main**（必須）
- 按欄位次序讀，標題文字唔拘，由第 2 列開始；Excel 檔名喺程式最底 EXCEL_FILE 改

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| A 欄 輸出檔名 | 可選 | - |
| B 欄 開始頁 | 必填 | - |
| C 欄 結束頁 | 必填 | - |

**2. 唔係工作表**（必須）
- 要拆分嘅 PDF；檔名喺程式最底 SOURCE_PDF 改

**唔同名點算**：按欄位次序讀，標題文字唔拘；工作表名要一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `openpyxl.load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`os`

## 程式結構
- 函式 `def split_pdf_from_excel(excel_path, pdf_path, output_dir)`（第 5 行） — 指定 Main 工作表 + 純 openpyxl 暴力讀取版

## 執行方式
```powershell
python store/invoice_pdf/pdf_split.py
```

---

## PDF 加浮水印 / 頁碼

- **檔案路徑**：`store/invoice_pdf/pdf_stamp.py`
- **分類**：🧾 發票 / PDF
- **規模**：146 行 · 6287 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
每頁加斜放中英文浮水印（例如 機密、DRAFT）及 / 或頁尾頁碼。

> **程式碼內註解（Docstring）**：
> PDF 加浮水印 / 頁碼
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）。
>       --text 浮水印文字，支援中文；--page-numbers 頁尾加「1 / 12」。兩樣可以一齊用。
> 輸出：<檔名>_stamped.pdf，原檔唔會改動。
> 注意：浮水印只係提示，有 PDF 編輯軟件嘅人可以移除。
> 
> 例子
>     python pdf_stamp.py --pdf report.pdf --text 機密
>     python pdf_stamp.py --pdf report.pdf --page-numbers
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `io`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--text` | `-` | 浮水印文字，例如 機密 / DRAFT |
| `--opacity` | `0.2` | 浮水印深淺 0.05 至 1 |
| `--page-numbers` | `-` | 頁尾加頁碼 |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def new_path(src, name, out)`（第 32 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 43 行）
- 函式 `def text_mask(text, opacity)`（第 59 行） — 斜放文字嘅透明度圖；用圖片先可以支援中文字。
- 函式 `def image_object(width, height, space, data)`（第 79 行）
- 函式 `def overlay(width, height, mask, label)`（第 90 行） — 同頁面一樣大嘅透明頁，只有浮水印同頁碼。
- 函式 `def main()`（第 116 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_stamp.py --pdf <值> --text <值>
```

---

## PDF 表格 / 文字轉 Excel

- **檔案路徑**：`store/invoice_pdf/pdf_to_excel.py`
- **分類**：🧾 發票 / PDF
- **規模**：140 行 · 5669 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽出 PDF 內所有表格及文字到 Excel，金額自動變數字。

> **程式碼內註解（Docstring）**：
> PDF 表格 / 文字轉 Excel
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部。
> 輸出：<檔名>.xlsx：「表格清單」、每個表格一張工作表、「全部文字」。
>       1,234.50 同 (500.00) 會變數字；單據編號、0 字頭編號會保留文字。
> 注意：掃描 PDF 只有圖片，冇文字可以抽，程式會話你知邊幾頁。轉完請核對總數。
>       銀行月結單請用「銀行月結單 PDF 自動提取交易轉 Excel」。
> 
> 例子
>     python pdf_to_excel.py --pdf invoice.pdf
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
**讀取 / 輸入來源**：
- `pdfplumber.open()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pdfplumber` — 提取 PDF 表格與文字
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5（留空 = 全部） |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def new_path(src, name, out)`（第 35 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 46 行）
- 函式 `def parse_pages(spec, total)`（第 59 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def write_sheet(ws, rows)`（第 76 行） — 寫入資料列；'=' 開頭嘅文字唔會變公式。
- 函式 `def to_number(text)`（第 92 行） — 只轉換明顯係金額 / 數量嘅文字，避免改壞編號。
- 函式 `def main()`（第 103 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_to_excel.py --pdf <值> --pages <值>
```

---

## PDF 轉圖片 (PNG / JPG)

- **檔案路徑**：`store/invoice_pdf/pdf_to_images.py`
- **分類**：🧾 發票 / PDF
- **規模**：95 行 · 3443 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每頁轉成圖片，方便貼入 Word、PPT 或者電郵。

> **程式碼內註解（Docstring）**：
> PDF 轉圖片 (PNG / JPG)
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部；--dpi 150 一般夠用，列印用 300。
> 輸出：<檔名>_images 資料夾。
> 
> 例子
>     python pdf_to_images.py --pdf report.pdf --pages 1-3 --dpi 200
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- `pypdfium2` — 第三方功能套件
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--pages` | `-` | 頁碼，例如 1-3,5（留空 = 全部） |
| `--dpi` | `150` | 解像度 72 至 600 |
| `--format` | `png` | png 或 jpg |
| `--out` | `-` | 輸出資料夾名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 23 行）
- 函式 `def new_path(src, name, out)`（第 28 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 39 行）
- 函式 `def parse_pages(spec, total)`（第 52 行） — '1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。
- 函式 `def main()`（第 69 行）

## 執行方式
```powershell
python store/invoice_pdf/pdf_to_images.py --pdf <值> --pages <值>
```

---

## 單據 / 發票檔案批量改名 (YYYYMMDD_供應商_金額)

- **檔案路徑**：`store/invoice_pdf/rename_receipts.py`
- **分類**：🧾 發票 / PDF
- **規模**：147 行 · 5544 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取檔案列表或對照 Excel，自動將掃描單據如 IMG_001.pdf 批量改名為標準格式，方便審計查數。

> **程式碼內註解（Docstring）**：
> Batch-rename scanned receipts / invoices to YYYYMMDD_Vendor_Amount.ext (covers idea_invoice_rename).
> 
> Step 1 - make a mapping sheet listing every file in the folder:
>     python rename_receipts.py --folder scans --make-template
>     -> scans/rename_map.xlsx with columns File | Date | Vendor | Amount
>        (fill in Date, Vendor, Amount; leave a row blank to skip that file)
> Step 2 - preview (nothing is renamed):
>     python rename_receipts.py --folder scans --map scans/rename_map.xlsx
> Step 3 - rename for real:
>     python rename_receipts.py --folder scans --map scans/rename_map.xlsx --apply
> 
> New name: 20261205_ABC_Trading_Ltd_1234.50.pdf
>     * date accepts Excel dates, 2026-12-05, 05/12/2026 (day first)
>     * vendor: characters not allowed in file names removed, spaces -> "_"
>     * amount: 2 decimals, no thousands separator
>     * if the name is taken, _2, _3 ... is added
>     * every rename is written to rename_log.csv (old name, new name, time)
>       so you can trace or undo it.
> 
> Dependencies: standard library, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 單據檔案資料夾

**2. 第一張工作表（名稱任意）**（參數 `--map`，可選）
- 先用 --make-template 產生，再填 Date、Vendor、Amount

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| File | 必填 | - |
| Date | 必填 | - |
| Vendor | 必填 | - |
| Amount | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--make-template` | `-` | - |
| `--map` | `-` | Excel with File, Date, Vendor, Amount |
| `--apply` | `-` | really rename (default = preview only) |

## 程式結構
- 函式 `def to_date(v)`（第 35 行）
- 函式 `def clean(s, max_len)`（第 49 行）
- 函式 `def make_template(folder)`（第 55 行）
- 函式 `def main()`（第 72 行）

## 執行方式
```powershell
python store/invoice_pdf/rename_receipts.py --folder <值> --make-template <值>
```

---

## 應計費用 (Accrual) 月底沖銷追蹤

- **檔案路徑**：`store/tax_finance/accrual_reversal_tracker.py`
- **分類**：💰 稅務 / 財務
- **規模**：101 行 · 4655 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
追蹤本月 Accrual 同下月 Reversal 有冇漏沖銷。

> **程式碼內註解（Docstring）**：
> Accrual vs next-month reversal tracker (covers py_acc_03).
> 
> Checks that every accrual booked this month is reversed next month, for
> the same amount, and lists anything left over.
> 
> Input : one Excel/CSV of journal lines (both months) with columns
>           Ref, Type, Date, Amount[, Description]
>         Type = "Accrual" or "Reversal" (any text starting with ACC / REV)
>         Ref  = the accrual reference used on both entries
>         (Reversal amounts may be negative or positive - only size is compared.)
> Output: Excel with
>           "Not reversed"     accruals with no reversal yet (days outstanding)
>           "Amount mismatch"  reversal amount <> accrual amount
>           "Reversal only"    reversals with no matching accrual
>           "All"              full match table
> 
> Example
>     python accrual_reversal_tracker.py --input accruals_nov_dec.xlsx --as-at 2026-12-31
>     python accrual_reversal_tracker.py --input je.csv --type-col "Entry Type" --max-days 30
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- Type 以 ACC / REV 開頭

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--ref-col` |
| Type | 必填 | `--type-col` |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `m.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--ref-col` | `Ref` | - |
| `--type-col` | `Type` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--as-at` | `-` | - |
| `--max-days` | `30` | flag accruals older than this |
| `--out` | `Accrual_Reversal_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 34 行）
- 函式 `def main()`（第 41 行）

## 執行方式
```powershell
python store/tax_finance/accrual_reversal_tracker.py --input <值> --sheet <值>
```

---

## 應收 / 應付帳齡分析（AR / AP，可自訂欄位）

- **檔案路徑**：`store/tax_finance/aging_report.py`
- **分類**：💰 稅務 / 財務
- **規模**：127 行 · 5297 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取未收發票 Excel，按截止日期自動分組到 0-30、31-60、61-90、90+ 日區間，並按客戶匯總列出逾期金額。

> **程式碼內註解（Docstring）**：
> AR / AP aging report 0-30 / 31-60 / 61-90 / 90+ (covers idea_ar_aging, py_acc_02).
> 
> Input : Excel/CSV of open (unpaid) invoices with at least
>         party, invoice number, invoice date (or due date) and open amount.
> Output: Excel with sheets
>         "Summary"  - one row per customer / vendor, amount per bucket, total
>         "Detail"   - every invoice with days and bucket
>         "Over90"   - invoices older than 90 days
> 
> Example
>     python aging_report.py --type AR --input open_ar.xlsx --as-at 2026-12-31
>     python aging_report.py --type AP --input open_ap.csv --age-from due --date-col "Due Date"
> 
> Assumptions (change with options)
>     --party-col  Party       customer (AR) or vendor (AP) name
>     --inv-col    Invoice     invoice number
>     --date-col   Date        date used for ageing
>     --amt-col    Amount      open amount (credit notes negative)
>     --age-from   invoice     "invoice" = days since the date;
>                              "due" = days past the due date (not-yet-due -> "Current")
>     Buckets: 0-30, 31-60, 61-90, 90+ (edit BUCKETS below).
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Party | 必填 | `--party-col` |
| Invoice | 必填 | `--inv-col` |
| Date | 必填 | `--date-col` |
| Amount | 必填 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `detail.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--type` | `AR` | - |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--as-at` | `-` | yyyy-mm-dd (default today) |
| `--party-col` | `Party` | - |
| `--inv-col` | `Invoice` | - |
| `--date-col` | `Date` | - |
| `--amt-col` | `Amount` | - |
| `--age-from` | `invoice` | - |
| `--dayfirst` | `-` | text dates are DD/MM/YYYY |
| `--out` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def bucket(days, age_from)`（第 45 行）
- 函式 `def format_book(path)`（第 57 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/tax_finance/aging_report.py --type <值> --input <值>
```

---

## 資料表異常數值偵測 (Z-Score / IQR)

- **檔案路徑**：`store/tax_finance/amount_anomaly_detect.py`
- **分類**：💰 稅務 / 財務
- **規模**：131 行 · 6517 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描資料庫交易金額，標記統計上極端異常嘅紀錄。

> **程式碼內註解（Docstring）**：
> 資料表異常數值偵測 Z-Score / IQR (covers py2_db_05)
> 
> Input : --db SQLite file (read-only) and either --table with --amount-col, or
>         --query "SELECT ..." for your own selection.
>         --group-col compares each amount only with others in its group
>         (e.g. account or supplier), which finds "big for this supplier".
>         --method zscore (|z| > --z, default 3) or iqr (outside Q1 - k*IQR ..
>         Q3 + k*IQR, k = --k default 1.5) or both.
>         Groups with fewer than --min-group rows are skipped (too few to judge).
> Output: Excel (--out) with
>           "Outliers" flagged rows with the group's mean, median, z-score, IQR limits
>           "Groups"   statistics per group and number of outliers
>           "All"      every row with its scores (for filtering yourself)
> 
> Example
>     python amount_anomaly_detect.py --db ledger.db --table payments --amount-col amount --group-col method
>     python amount_anomaly_detect.py --db ledger.db --query "SELECT * FROM invoices WHERE invoice_date >= '2026-07-01'" --amount-col total --method iqr
> 
> Dependencies: sqlite3, pandas, numpy (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--db`，必須）
- SQLite 資料庫；資料表用 --table 指定，要有 --amount-col 填嘅金額欄（可加 --group-col 分組欄）

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `numpy` — 數值運算與陣列計算
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `sqlite3`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `-` | - |
| `--table` | `-` | - |
| `--query` | `-` | - |
| `--amount-col` | `-` | - |
| `--group-col` | `-` | - |
| `--method` | `both` | - |
| `--z` | `3.0` | - |
| `--k` | `1.5` | - |
| `--min-group` | `8` | - |
| `--out` | `anomalies.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 29 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 57 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 68 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 77 行）

## 執行方式
```powershell
python store/tax_finance/amount_anomaly_detect.py --db <值> --table <值>
```

---

## 審批額度邊界測試矩陣

- **檔案路徑**：`store/tax_finance/approval_limit_cases.py`
- **分類**：💰 稅務 / 財務
- **規模**：220 行 · 10665 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按審批級別同額度產生低於、等於同高於上限嘅單據，列出預期批核人。

> **程式碼內註解（Docstring）**：
> 審批額度邊界測試矩陣 (covers n300_py_095)
> 
> 按審批級別同額度產生低於、等於同高於上限嘅單據，列出預期批核人。
> 
> Input :
>     --limits     審批額度表，欄位：Level、Approver、Limit（最高一級可以留空，代表冇上限），可加 Type（必填）
>     --step       最小金額單位（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Approval_Limit_Cases.xlsx，每級有低過、等於同高過上限嘅單據同預期批核人
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python approval_limit_cases.py --limits limits.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--limits`，必須）
- 審批額度表，欄位：Level、Approver、Limit（最高一級可以留空，代表冇上限），可加 Type

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Level | 必填 | - |
| Approver | 必填 | - |
| Limit | 必填 | - |
| Type | 可選 | 類型 |

**唔同名點算**：欄名唔同：填 --map，例如 Level=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--limits` | `-` | 審批額度表，欄位：Level、Approver、Limit（最高一級可以留空，代表冇上限），可加 Type（必填） |
| `--step` | `0.01` | 最小金額單位 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 170 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 176 行）
- 函式 `def main()`（第 203 行）

## 執行方式
```powershell
python store/tax_finance/approval_limit_cases.py --limits <值> --step <值>
```

---

## 應收帳齡分析（AR 簡易版，自動讀 data_in）

- **檔案路徑**：`store/tax_finance/ar_aging_report.py`
- **分類**：💰 稅務 / 財務
- **規模**：105 行 · 4213 bytes · 更新時間 `2026-12-20 03:19`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取未收發票 Excel/CSV，按截止日期自動分組到 Current / 1-30 / 31-60 / 61-90 / 90+ 日區間，並按客戶匯總輸出雙工作表 Excel。

> **程式碼內註解（Docstring）**：
> 應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+)。
> 
> 讀取 PYSTORE_DATA_IN 內嘅未收發票 Excel/CSV，按截止日期自動分組到
> Current / 0-30 / 31-60 / 61-90 / 90+ 日區間，並輸出客戶匯總同明細至
> PYSTORE_DATA_OUT/ar_aging_report.xlsx。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 留空就用 data_in 第一個檔案

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Customer | 必填 | `--customer` |
| DueDate | 必填 | `--date` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `pivot.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 未收發票檔名（放於 data_in） |
| `--customer` | `Customer` | 客戶名稱欄位 |
| `--date` | `DueDate` | 到期日 / 發票日期欄位 |
| `--amount` | `Amount` | 未收金額欄位 |
| `--cutoff` | `-` | 截止日期 YYYY-MM-DD |
| `--output` | `ar_aging_report.xlsx` | 輸出檔名 |

## 程式結構
- 函式 `def classify_bucket(days_overdue)`（第 17 行）
- 函式 `def main()`（第 29 行）

## 執行方式
```powershell
python store/tax_finance/ar_aging_report.py --file <值> --customer <值>
```

---

## 隨機抽樣工具 (Audit Sampling Generator)

- **檔案路徑**：`store/tax_finance/audit_sampling.py`
- **分類**：💰 稅務 / 財務
- **規模**：177 行 · 8899 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
支援分層抽樣與固定隨機種子 (Seed)，輸出審計抽查樣本表。

> **程式碼內註解（Docstring）**：
> 隨機抽樣工具 Audit Sampling Generator (covers py2_xl_08)
> 
> Input : --input population (Excel/CSV), e.g. all journal lines or invoices.
>         Methods (--method):
>           random      simple random sample of --n rows
>           stratified  --strata-col splits the population (e.g. Account, Branch);
>                       --n is shared out in proportion to each stratum's size
>                       (at least --min-per-stratum each), or --per-stratum K
>           mus         monetary unit sampling on --amount-col: systematic
>                       selection by cumulative amount with a random start, so
>                       bigger items are more likely to be picked
>         --key-items X: every row with |amount| >= X is selected in full first
>         (key items), and the sample is drawn from the rest.
>         --seed fixes the random numbers so the same sample can be re-performed
>         (write the seed in your working paper).
> Output: Excel (--out) with
>           "Sample"      selected rows with Selection Reason and Sample No.
>           "Parameters"  method, seed, n, population count and amount, interval
>                         (MUS), key-item threshold, date and time
>           "Strata"      population and sample count / amount per stratum
> 
> Example
>     python audit_sampling.py --input je_2026.xlsx --method random --n 25 --seed 2026
>     python audit_sampling.py --input sales_inv.xlsx --method stratified --strata-col Branch --n 40 --seed 7
>     python audit_sampling.py --input ap_payments.xlsx --method mus --amount-col Amount --n 30 --key-items 500000 --seed 11
> 
> Dependencies: pandas, openpyxl (numpy comes with pandas)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 母體清單，其他欄照輸出；mus 要有金額欄，stratified 要有分層欄

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| （你用 --amount-col 填嘅欄名） | 可選 | `--amount-col` |
| （你用 --strata-col 填嘅欄名） | 可選 | `--strata-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `numpy` — 數值運算與陣列計算
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--method` | `random` | - |
| `--n` | `25` | - |
| `--seed` | `-` | - |
| `--amount-col` | `-` | - |
| `--strata-col` | `-` | - |
| `--per-stratum` | `-` | - |
| `--min-per-stratum` | `1` | - |
| `--key-items` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 38 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 43 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 71 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 82 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 91 行）

## 執行方式
```powershell
python store/tax_finance/audit_sampling.py --input <值> --method <值>
```

---

## 銀行付款檔測試驗證器

- **檔案路徑**：`store/tax_finance/bank_file_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：291 行 · 14083 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按銀行提供欄位規格核對測試付款檔嘅總數、總額、日期同戶口格式，結果只作 UAT 檢查。

> **程式碼內註解（Docstring）**：
> 銀行付款檔測試驗證器 (covers n300_py_086)
> 
> 按銀行提供欄位規格核對測試付款檔嘅總數、總額、日期同戶口格式，結果只作 UAT 檢查。
> 
> Input :
>     --file       測試付款檔（CSV 或 Excel，有標題列）（必填）
>     --spec       銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填）
>     --count      預期付款筆數
>     --total      預期付款總額
>     --pay-date   預期付款日
>     --amount-col 金額欄名（預設 Amount）
>     --date-col   付款日欄名（預設 Date）
>     --account-col 收款戶口欄名（預設 Account）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Bank_File_Check.xlsx，只作 UAT 檢查，唔會連去銀行或者付款；戶口號碼會遮蓋
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python bank_file_check.py --file file.xlsx --spec spec.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）
- 其他欄名要同規格表嘅 Field 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Amount | 必填 | `--amount-col` |
| Date | 可選 | `--date-col` |
| Account | 可選 | `--account-col` |

**2. 第一張工作表（名稱任意）**（參數 `--spec`，必須）
- 銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Field | 必填 | - |
| Type | 必填 | 類型 |
| Required | 可選 | - |
| MaxLen | 可選 | - |
| Pattern | 可選 | - |
| Format | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Field=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 測試付款檔（CSV 或 Excel，有標題列）（必填） |
| `--spec` | `-` | 銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填） |
| `--count` | `-` | 預期付款筆數 |
| `--total` | `-` | 預期付款總額 |
| `--pay-date` | `-` | 預期付款日 |
| `--amount-col` | `Amount` | 金額欄名 |
| `--date-col` | `Date` | 付款日欄名 |
| `--account-col` | `Account` | 收款戶口欄名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 48 行）
- 函式 `def txt(v)`（第 53 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 62 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 105 行）
- 函式 `def num(series)`（第 109 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 124 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 137 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 149 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 189 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def show(v)`（第 195 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 200 行）
- 函式 `def main()`（第 268 行）

## 執行方式
```powershell
python store/tax_finance/bank_file_check.py --file <值> --spec <值>
```

---

## Benford 首位數分布審計檢查

- **檔案路徑**：`store/tax_finance/benford_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：231 行 · 11115 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較交易金額首位數分布同 Benford 理論值，標示值得抽查嘅範圍，唔會直接判定錯誤。

> **程式碼內註解（Docstring）**：
> Benford 首位數分布審計檢查 (covers n300_py_140)
> 
> 比較交易金額首位數分布同 Benford 理論值，標示值得抽查嘅範圍，唔會直接判定錯誤。
> 
> Input :
>     --data       交易表，有金額欄（必填）
>     --col        金額欄名（預設 Amount）
>     --min        金額絕對值細過幾多就唔計（預設 10）
>     --group      分組欄名，例如 Vendor（會逐組計偏差）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Benford.xlsx，工作表：First Digit、First Two、Groups、Sample；只係抽查參考，唔代表有錯
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python benford_check.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Amount | 必填 | `--col` |
| （你用 --group 填嘅欄名） | 可選 | `--group` |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `math`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 交易表，有金額欄（必填） |
| `--col` | `Amount` | 金額欄名 |
| `--min` | `10` | 金額絕對值細過幾多就唔計 |
| `--group` | `-` | 分組欄名，例如 Vendor（會逐組計偏差） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 121 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 133 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 173 行）
- 函式 `def main()`（第 212 行）

## 執行方式
```powershell
python store/tax_finance/benford_check.py --data <值> --col <值>
```

---

## 損益兩平點 (Break-even) 敏感度分析

- **檔案路徑**：`store/tax_finance/breakeven_sensitivity.py`
- **分類**：💰 稅務 / 財務
- **規模**：116 行 · 5904 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
測試售價、變動成本同固定成本變動下嘅盈虧平衡量。

> **程式碼內註解（Docstring）**：
> 損益兩平點 Break-even 敏感度分析 (covers py2_acc_10)
> 
> Input : command-line figures (no file needed)
>           --price  selling price per unit
>           --vc     variable cost per unit
>           --fc     fixed costs for the period
>           --steps  % changes to test, default "-20,-10,-5,0,5,10,20"
>           --target-profit optional profit target
> Output: Excel with
>           "Base"          contribution margin, CM ratio, break-even units and sales,
>                           units for target profit, margin of safety (if --volume given)
>           "Price x VC"    grid of break-even units when price and variable cost change
>           "FC sensitivity" break-even units when fixed costs change
>           "One-way"       effect of each driver alone (tornado-style table)
>         Cells where price <= variable cost show "NO BE" (never breaks even).
> 
> Example
>     python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000
>     python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000 --volume 12000 --target-profit 100000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `math`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--price` | `-` | - |
| `--vc` | `-` | - |
| `--fc` | `-` | - |
| `--steps` | `-20,-10,-5,0,5,10,20` | - |
| `--volume` | `-` | expected sales units, for margin of safety |
| `--target-profit` | `0` | - |
| `--out` | `breakeven.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 29 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 57 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def be_units(price, vc, fc, profit)`（第 68 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/tax_finance/breakeven_sensitivity.py --price <值> --vc <值>
```

---

## Budget vs Actual 預算差異分析表

- **檔案路徑**：`store/tax_finance/budget_vs_actual.py`
- **分類**：💰 稅務 / 財務
- **規模**：104 行 · 5003 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較預算與實際開支，標示超支金額同百分比異常項目。

> **程式碼內註解（Docstring）**：
> Budget vs Actual variance analysis (covers py_acc_07).
> 
> Input : either one file with Account, Budget, Actual columns, or two files
>         (--budget and --actual), each with Account + Amount, joined by account.
>         Optional column Type: "Revenue" lines are adverse when actual < budget;
>         everything else is treated as cost (adverse when actual > budget).
> Output: Excel "Variance" sheet with Variance, Variance %, Adverse?, Flag;
>         rows that breach BOTH --pct and --amt are red, "Flagged" sheet lists them.
> 
> Example
>     python budget_vs_actual.py --input bva_dec.xlsx --pct 10 --amt 5000
>     python budget_vs_actual.py --budget budget.xlsx --actual tb_dec.xlsx --acct-col "Account Code"
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，同其他來源揀一樣）
- 一個檔案做法；Type 填 Revenue＝收入

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Budget | 必填 | - |
| Actual | 必填 | - |
| Type | 可選 | `--type-col` |

**2. 第一張工作表（名稱任意）**（參數 `--budget`，同其他來源揀一樣）
- 兩個檔案做法

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Amount | 必填 | `--amount-col` |
| Type | 可選 | `--type-col` |

**3. 第一張工作表（名稱任意）**（參數 `--actual`，同其他來源揀一樣）
- 兩個檔案做法

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Amount | 必填 | `--amount-col` |
| Type | 可選 | `--type-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | one file with Account, Budget, Actual |
| `--budget` | `-` | budget file (Account, Amount) |
| `--actual` | `-` | actual file (Account, Amount) |
| `--acct-col` | `Account` | - |
| `--amount-col` | `Amount` | amount column in --budget/--actual files |
| `--type-col` | `Type` | - |
| `--pct` | `10.0` | flag if |variance %%| >= this |
| `--amt` | `1000.0` | ... and |variance| >= this |
| `--out` | `Budget_vs_Actual.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 26 行）
- 函式 `def main()`（第 33 行）

## 執行方式
```powershell
python store/tax_finance/budget_vs_actual.py --input <值> --budget <值>
```

---

## 現金流預測準確度回顧

- **檔案路徑**：`store/tax_finance/cash_forecast_review.py`
- **分類**：💰 稅務 / 財務
- **規模**：223 行 · 10675 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較每週預測同實際收支，計算誤差同偏向，搵出最常估錯嘅類別。

> **程式碼內註解（Docstring）**：
> 現金流預測準確度回顧 (covers n300_py_145)
> 
> 比較每週預測同實際收支，計算誤差同偏向，搵出最常估錯嘅類別。
> 
> Input :
>     --data       預測對實際表，欄位：Week、Category、Forecast、Actual（收入正數、支出負數）（必填）
>     --tol        誤差百分之幾內當作準確（預設 10）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Cash_Forecast_Review.xlsx，工作表：By Category、By Week、Largest Misses
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python cash_forecast_review.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 預測對實際表，欄位：Week、Category、Forecast、Actual（收入正數、支出負數）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Week | 必填 | - |
| Category | 必填 | - |
| Forecast | 必填 | - |
| Actual | 必填 | 實際結果、Actual Result |

**唔同名點算**：欄名唔同：填 --map，例如 Week=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 預測對實際表，欄位：Week、Category、Forecast、Actual（收入正數、支出負數）（必填） |
| `--tol` | `10` | 誤差百分之幾內當作準確 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 118 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 130 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 170 行） — 報告用文字：日期只顯示日子。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 206 行）

## 執行方式
```powershell
python store/tax_finance/cash_forecast_review.py --data <值> --tol <值>
```

---

## 期間關閉後入帳測試分析

- **檔案路徑**：`store/tax_finance/closed_period_test.py`
- **分類**：💰 稅務 / 財務
- **規模**：215 行 · 11166 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用期間狀態表核對入帳時間同會計日期，列出喺已關閉期間成功入帳嘅交易。

> **程式碼內註解（Docstring）**：
> 期間關閉後入帳測試分析 (covers n300_py_099)
> 
> 用期間狀態表核對入帳時間同會計日期，列出喺已關閉期間成功入帳嘅交易。
> 
> Input :
>     --txns       入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填）
>     --periods    期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Closed_Period_Check.xlsx，工作表：Violations、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python closed_period_test.py --txns txns.xlsx --periods periods.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--txns`，必須）
- 入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Posting Date | 必填 | - |
| Created | 必填 | 開單日期、Created Date |
| Company | 可選 | 公司 |
| User | 可選 | 用戶、使用者 |
| Module | 可選 | 模組、功能模組 |

**2. 第一張工作表（名稱任意）**（參數 `--periods`，必須）
- 期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Period | 必填 | - |
| Closed | 必填 | 關閉日期、Closed Date |
| Reopened | 可選 | - |
| Company | 可選 | 公司 |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--txns` | `-` | 入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填） |
| `--periods` | `-` | 期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 100 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 198 行）

## 執行方式
```powershell
python store/tax_finance/closed_period_test.py --txns <值> --periods <值>
```

---

## 會計科目表 (COA) 健康檢查

- **檔案路徑**：`store/tax_finance/coa_health_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：270 行 · 13046 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出長期冇使用、名稱相似、編號不規則同狀態停用但仍有餘額嘅科目。

> **程式碼內註解（Docstring）**：
> 會計科目表 (COA) 健康檢查 (covers n300_py_150)
> 
> 列出長期冇使用、名稱相似、編號不規則同狀態停用但仍有餘額嘅科目。
> 
> Input :
>     --coa        科目表，欄位：Account、Name，可加 Type、Status（必填）
>     --activity   科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）
>     --months     幾多個月冇交易當作冇使用（預設 12）
>     --similar    名稱相似度門檻（預設 0.85）
>     --inactive   停用狀態（預設 Inactive;Blocked;停用）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     COA_Health.xlsx，工作表：Issues、Similar Names、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python coa_health_check.py --coa coa.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--coa`，必須）
- 科目表，欄位：Account、Name，可加 Type、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Name | 必填 | 姓名、名稱 |
| Type | 可選 | 類型 |
| Status | 可選 | 狀態 |

**2. 第一張工作表（名稱任意）**（參數 `--activity`，可選）
- 科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Date | 可選 | 日期 |
| Amount | 可選 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Account=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `difflib`, `itertools`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--coa` | `-` | 科目表，欄位：Account、Name，可加 Type、Status（必填） |
| `--activity` | `-` | 科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額） |
| `--months` | `12` | 幾多個月冇交易當作冇使用 |
| `--similar` | `0.85` | 名稱相似度門檻 |
| `--inactive` | `Inactive;Blocked;停用` | 停用狀態 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 49 行）
- 函式 `def txt(v)`（第 54 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 63 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 106 行）
- 函式 `def num(series)`（第 110 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 125 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 138 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 143 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 155 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 195 行）
- 函式 `def main()`（第 249 行）

## 執行方式
```powershell
python store/tax_finance/coa_health_check.py --coa <值> --activity <值>
```

---

## 員工佣金 / 花紅階梯式計算器

- **檔案路徑**：`store/tax_finance/commission_tiers.py`
- **分類**：💰 稅務 / 財務
- **規模**：127 行 · 5898 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取銷售業績自動套用唔同達標檔位計出應發佣金。

> **程式碼內註解（Docstring）**：
> 員工佣金 / 花紅階梯式計算器 (covers py2_acc_08)
> 
> Input : 1. sales file (Excel/CSV) with Employee and Sales (one row per employee,
>            or many rows that are summed per employee)
>         2. tiers, either --tiers "0:0,100000:2,300000:3.5,500000:5"
>            (from-amount : rate %) or --tiers-file with columns From, Rate %
>         --mode slab        whole sales amount at the rate of the highest tier reached
>                progressive each part of sales at its own tier rate (like tax bands)
>         --cap optional maximum commission per employee.
> Output: Excel "Commission" (sales, tier reached, rate, commission, breakdown),
>         "Tiers" (the table used) and "Total".
> 
> Example
>     python commission_tiers.py --input sales_q4.xlsx --tiers "0:0,100000:2,300000:3.5"
>     python commission_tiers.py --input sales.csv --tiers-file tiers.xlsx --mode progressive --cap 50000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| Sales | 必填 | `--sales-col` |

**2. 第一張工作表（名稱任意）**（參數 `--tiers-file`，同其他來源揀一樣）
- 唔用檔案可以改用 --tiers

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From | 必填 | - |
| Rate % | 必填 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--emp-col` | `Employee` | - |
| `--sales-col` | `Sales` | - |
| `--tiers` | `-` | - |
| `--tiers-file` | `-` | - |
| `--mode` | `slab` | - |
| `--cap` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 26 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def calc(sales, tiers, mode)`（第 70 行）
- 函式 `def main()`（第 87 行）

## 執行方式
```powershell
python store/tax_finance/commission_tiers.py --input <值> --emp-col <值>
```

---

## 集團合併抵銷分錄試算

- **檔案路徑**：`store/tax_finance/consolidation_elim.py`
- **分類**：💰 稅務 / 財務
- **規模**：246 行 · 12340 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按公司試算表同抵銷規則產生合併工作底稿，列出未能抵銷嘅往來差額。

> **程式碼內註解（Docstring）**：
> 集團合併抵銷分錄試算 (covers n300_py_149)
> 
> 按公司試算表同抵銷規則產生合併工作底稿，列出未能抵銷嘅往來差額。
> 
> Input :
>     --tb         各公司試算表，欄位：Company、Account、Amount（借正貸負，已轉做集團貨幣），可加 Name、Partner（往來公司）（必填）
>     --rules      抵銷規則表，欄位：Rule、Account A、Account B（例如應收集團公司對應付集團公司）（必填）
>     --tol        容忍差額（預設 1）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Consolidation.xlsx，工作表：Worksheet、Eliminations、Unmatched
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python consolidation_elim.py --tb tb.xlsx --rules rules.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tb`，必須）
- 各公司試算表，欄位：Company、Account、Amount（借正貸負，已轉做集團貨幣），可加 Name、Partner（往來公司）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Company | 必填 | 公司 |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |
| Name | 可選 | 姓名、名稱 |
| Partner | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--rules`，必須）
- 抵銷規則表，欄位：Rule、Account A、Account B（例如應收集團公司對應付集團公司）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Rule | 必填 | - |
| Account A | 必填 | - |
| Account B | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Company=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tb` | `-` | 各公司試算表，欄位：Company、Account、Amount（借正貸負，已轉做集團貨幣），可加 Name、Partner（往來公司）（必填） |
| `--rules` | `-` | 抵銷規則表，欄位：Rule、Account A、Account B（例如應收集團公司對應付集團公司）（必填） |
| `--tol` | `1` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 119 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 124 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 136 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 176 行）
- 函式 `def main()`（第 228 行）

## 執行方式
```powershell
python store/tax_finance/consolidation_elim.py --tb <值> --rules <值>
```

---

## 共用成本分攤計算器

- **檔案路徑**：`store/tax_finance/cost_allocation.py`
- **分類**：💰 稅務 / 財務
- **規模**：242 行 · 11813 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按人數、面積或收入比例分攤成本，處理捨入尾差並輸出分錄草稿。

> **程式碼內註解（Docstring）**：
> 共用成本分攤計算器 (covers n300_py_148)
> 
> 按人數、面積或收入比例分攤成本，處理捨入尾差並輸出分錄草稿。
> 
> Input :
>     --costs      共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填）
>     --drivers    分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Cost_Allocation.xlsx，工作表：Allocation、Matrix、Journal；捨入尾差會處理，總額一定等於原成本
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python cost_allocation.py --costs costs.xlsx --drivers drivers.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--costs`，必須）
- 共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Cost | 必填 | - |
| Amount | 必填 | 金額 |
| Driver | 必填 | - |
| Account | 可選 | 科目、科目編號 |
| From Dept | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--drivers`，必須）
- 分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Department | 必填 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Cost=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--costs` | `-` | 共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填） |
| `--drivers` | `-` | 分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 171 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 176 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 190 行）
- 函式 `def main()`（第 225 行）

## 執行方式
```powershell
python store/tax_finance/cost_allocation.py --costs <值> --drivers <值>
```

---

## 客戶付款行為評分表

- **檔案路徑**：`store/tax_finance/customer_payment_score.py`
- **分類**：💰 稅務 / 財務
- **規模**：231 行 · 11546 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用歷史收款計算平均遲付日數、波幅同近期趨勢，分成低、中、高風險。

> **程式碼內註解（Docstring）**：
> 客戶付款行為評分表 (covers n300_py_143)
> 
> 用歷史收款計算平均遲付日數、波幅同近期趨勢，分成低、中、高風險。
> 
> Input :
>     --receipts   收款表，欄位：Customer、Due Date、Paid Date、Amount（未付就留空 Paid Date）（必填）
>     --asof       計至邊日（留空就係今日）
>     --medium     中風險分數（預設 30）
>     --high       高風險分數（預設 60）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Customer_Score.xlsx，按風險排序，附計分原因
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python customer_payment_score.py --receipts receipts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--receipts`，必須）
- 收款表，欄位：Customer、Due Date、Paid Date、Amount（未付就留空 Paid Date）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Customer | 必填 | 客戶 |
| Due Date | 必填 | 到期日 |
| Paid Date | 必填 | - |
| Amount | 必填 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Customer=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--receipts` | `-` | 收款表，欄位：Customer、Due Date、Paid Date、Amount（未付就留空 Paid Date）（必填） |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--medium` | `30` | 中風險分數 |
| `--high` | `60` | 高風險分數 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 185 行）
- 函式 `def main()`（第 212 行）

## 執行方式
```powershell
python store/tax_finance/customer_payment_score.py --receipts <值> --asof <值>
```

---

## 遞延收入確認時間表

- **檔案路徑**：`store/tax_finance/deferred_revenue.py`
- **分類**：💰 稅務 / 財務
- **規模**：270 行 · 13274 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按合約開始、結束日同收費計算每月確認收入、遞延餘額同提早終止影響。

> **程式碼內註解（Docstring）**：
> 遞延收入確認時間表 (covers n300_py_147)
> 
> 按合約開始、結束日同收費計算每月確認收入、遞延餘額同提早終止影響。
> 
> Input :
>     --contracts  合約表，欄位：Contract、Start、End、Amount，可加 Customer、Terminated（提早終止日）、Billed（開單日）（必填）
>     --method     daily 按日、monthly 按月平均（預設 daily）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Deferred_Revenue.xlsx，工作表：Recognition、Deferred Balance、Contracts、Journal
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python deferred_revenue.py --contracts contracts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--contracts`，必須）
- 合約表，欄位：Contract、Start、End、Amount，可加 Customer、Terminated（提早終止日）、Billed（開單日）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Contract | 必填 | - |
| Start | 必填 | - |
| End | 必填 | - |
| Amount | 必填 | 金額 |
| Customer | 可選 | 客戶 |
| Terminated | 可選 | - |
| Billed | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Contract=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--contracts` | `-` | 合約表，欄位：Contract、Start、End、Amount，可加 Customer、Terminated（提早終止日）、Billed（開單日）（必填） |
| `--method` | `daily` | daily 按日、monthly 按月平均 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 115 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 128 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 140 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 180 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 185 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 199 行）
- 函式 `def main()`（第 253 行）

## 執行方式
```powershell
python store/tax_finance/deferred_revenue.py --contracts <值> --method <值>
```

---

## 固定資產折舊計算表 (直線法 / 餘額遞減)

- **檔案路徑**：`store/tax_finance/depreciation_calc.py`
- **分類**：💰 稅務 / 財務
- **規模**：57 行 · 2121 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入資產成本、殘值、使用年期同折舊方法，即時計出逐年折舊額、累計折舊同帳面淨值 (NBV)，並匯出 Excel 折舊表到 data_out。

> **程式碼內註解（Docstring）**：
> 固定資產折舊計算表（直線法 SL / 雙倍餘額遞減 DB）
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--name` | `Office Asset` | - |
| `--cost` | `12000` | - |
| `--salvage` | `2000` | - |
| `--years` | `5` | - |
| `--method` | `sl` | - |

## 程式結構
- 函式 `def main()`（第 14 行）

## 執行方式
```powershell
python store/tax_finance/depreciation_calc.py --name <值> --cost <值>
```

---

## 單據編號連續性與重複測試

- **檔案路徑**：`store/tax_finance/doc_number_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：231 行 · 11107 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按公司、單據類型同年度檢查斷號、重複同錯誤前綴，並配對已取消單據。

> **程式碼內註解（Docstring）**：
> 單據編號連續性與重複測試 (covers n300_py_100)
> 
> 按公司、單據類型同年度檢查斷號、重複同錯誤前綴，並配對已取消單據。
> 
> Input :
>     --docs       單據表，欄位：Document，可加 Company、Type、Date、Status（必填）
>     --prefixes   正確字首表，欄位：Type、Prefix
>     --cancelled  視為取消嘅狀態（預設 Cancelled;Void;取消;作廢）
>     --by-year    每年重新編號（要有 Date）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Doc_Number_Check.xlsx，工作表：Gaps、Issues、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python doc_number_check.py --docs docs.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--docs`，必須）
- 單據表，欄位：Document，可加 Company、Type、Date、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Company | 可選 | 公司 |
| Type | 可選 | 類型 |
| Date | 可選 | 日期 |
| Status | 可選 | 狀態 |

**2. 第一張工作表（名稱任意）**（參數 `--prefixes`，可選）
- 正確字首表，欄位：Type、Prefix

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Type | 必填 | 類型 |
| Prefix | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--docs` | `-` | 單據表，欄位：Document，可加 Company、Type、Date、Status（必填） |
| `--prefixes` | `-` | 正確字首表，欄位：Type、Prefix |
| `--cancelled` | `Cancelled;Void;取消;作廢` | 視為取消嘅狀態 |
| `--by-year` | `-` | 每年重新編號（要有 Date） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 101 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 114 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 212 行）

## 執行方式
```powershell
python store/tax_finance/doc_number_check.py --docs <值> --prefixes <值>
```

---

## 壞帳撥備矩陣 (ECL 預期信用損失)

- **檔案路徑**：`store/tax_finance/ecl_provision_matrix.py`
- **分類**：💰 稅務 / 財務
- **規模**：161 行 · 7712 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
套用各帳齡區間損失率自動計出 Expected Credit Loss。

> **程式碼內註解（Docstring）**：
> 壞帳撥備矩陣 ECL 預期信用損失 (covers py2_acc_06)
> 
> Simplified approach (HKFRS 9 / IFRS 9 provision matrix) for trade receivables.
> 
> Input : 1. open receivables (Excel/CSV) with Customer, Amount and EITHER
>            Days Overdue OR Due Date (then give --as-at)
>         2. loss rates by bucket, either --rates-file (Excel/CSV with
>            From Days, To Days, Loss Rate %) or on the command line:
>            --rates "current=0.5,1-30=1.5,31-60=4,61-90=10,91-180=30,181+=60"
>            ("current" means not yet due / 0 days overdue or less)
>         Optional column "Specific %" overrides the matrix rate for that row
>         (for customers assessed individually, e.g. in liquidation = 100).
> Output: Excel with "Detail" (bucket, rate, ECL per invoice), "Matrix"
>         (balance, rate, ECL per bucket), "By customer", and "Journal"
>         (movement vs --opening allowance).
> 
> Example
>     python ecl_provision_matrix.py --input ar_open.xlsx --as-at 2026-12-31
>     python ecl_provision_matrix.py --input ar_open.xlsx --rates "current=1,1-90=5,91+=50" --opening 120000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Days Overdue 同 Due Date 至少要有一個

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Customer | 必填 | `--cust-col` |
| Amount | 必填 | `--amt-col` |
| Days Overdue | 可選 | `--days-col` |
| Due Date | 可選 | `--due-col` |
| Specific % | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--rates-file`，同其他來源揀一樣）
- 唔用檔案可以改用 --rates

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| From Days | 必填 | - |
| To Days | 必填 | - |
| Loss Rate % | 必填 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--as-at` | `-` | - |
| `--rates` | `-` | - |
| `--rates-file` | `-` | - |
| `--cust-col` | `Customer` | - |
| `--amt-col` | `Amount` | - |
| `--days-col` | `Days Overdue` | - |
| `--due-col` | `Due Date` | - |
| `--opening` | `-` | loss allowance brought forward |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def parse_rates(text)`（第 76 行）
- 函式 `def to_date(series)`（第 91 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/tax_finance/ecl_provision_matrix.py --input <值> --as-at <值>
```

---

## 員工報銷單據合規檢查

- **檔案路徑**：`store/tax_finance/expense_claim_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：144 行 · 6841 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查報銷金額超額、缺發票號、週末入帳或重複日期項目。

> **程式碼內註解（Docstring）**：
> Employee expense claim compliance check (covers py_acc_08).
> 
> Rules checked on every claim line (edit LIMITS / options to your policy):
>   * OVER LIMIT       amount above the per-category limit (LIMITS below or
>                      a --limits file with Category, Limit)
>   * NO RECEIPT NO.   receipt / invoice number blank
>   * WEEKEND          expense date on Saturday or Sunday
>   * HOLIDAY          expense date in a --holidays file (one date per line)
>   * SAME DAY TWICE   same employee + same category + same date more than once
>   * DUP RECEIPT      same receipt number used more than once (any employee)
>   * LATE CLAIM       submitted more than --late-days after the expense date
>                      (needs a Submitted column)
>   * ROUND AMOUNT     whole hundreds without cents (optional, --round)
> Input : claims Excel/CSV with Employee, Date, Category, Amount, Receipt No
>         [, Submitted]
> Output: Excel "Exceptions" (one row per issue) and "Claims" (all lines
>         with an Issues column).
> 
> Example
>     python expense_claim_check.py --input claims_dec.xlsx
>     python expense_claim_check.py --input claims.csv --limits limits.xlsx --holidays hk_holidays.txt --late-days 60
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| Date | 必填 | `--date-col` |
| Category | 必填 | `--cat-col` |
| Amount | 必填 | `--amt-col` |
| Receipt No | 必填 | `--rcpt-col` |
| Submitted | 可選 | `--sub-col` |

**2. 第一張工作表（名稱任意）**（參數 `--limits`，可選）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Category | 必填 | `--cat-col` |
| Limit | 必填 | - |

**3. 唔係工作表**（參數 `--holidays`，可選）
- 文字檔，每行一個日期 yyyy-mm-dd

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `exc.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--emp-col` | `Employee` | - |
| `--date-col` | `Date` | - |
| `--cat-col` | `Category` | - |
| `--amt-col` | `Amount` | - |
| `--rcpt-col` | `Receipt No` | - |
| `--sub-col` | `Submitted` | - |
| `--limits` | `-` | Excel/CSV with Category, Limit |
| `--holidays` | `-` | text file, one yyyy-mm-dd per line |
| `--late-days` | `90` | - |
| `--round` | `-` | flag round amounts (e.g. 300.00) |
| `--dayfirst` | `-` | - |
| `--out` | `Expense_Claim_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 38 行）
- 函式 `def main()`（第 45 行）

## 執行方式
```powershell
python store/tax_finance/expense_claim_check.py --input <值> --emp-col <值>
```

---

## 期間費用異常變動解釋清單

- **檔案路徑**：`store/tax_finance/expense_flux_review.py`
- **分類**：💰 稅務 / 財務
- **規模**：230 行 · 11386 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按科目比較上月同過去平均，揀出超出金額同百分比門檻項目，產生待填原因表。

> **程式碼內註解（Docstring）**：
> 期間費用異常變動解釋清單 (covers n300_py_139)
> 
> 按科目比較上月同過去平均，揀出超出金額同百分比門檻項目，產生待填原因表。
> 
> Input :
>     --data       費用明細或者月結表，欄位：Period（例如 2026-01）、Account、Amount，可加 Name、Department（必填）
>     --month      要檢查嘅月份（留空就用最後一個月）
>     --amount     金額門檻（預設 10000）
>     --pct        百分比門檻（預設 20）
>     --months     用之前幾多個月計平均（預設 6）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Expense_Flux.xlsx，工作表：To Explain（有原因欄）、All、Trend
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python expense_flux_review.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 費用明細或者月結表，欄位：Period（例如 2026-01）、Account、Amount，可加 Name、Department

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Period | 必填 | - |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |
| Name | 可選 | 姓名、名稱 |
| Department | 可選 | 部門 |

**唔同名點算**：欄名唔同：填 --map，例如 Period=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 費用明細或者月結表，欄位：Period（例如 2026-01）、Account、Amount，可加 Name、Department（必填） |
| `--month` | `-` | 要檢查嘅月份（留空就用最後一個月） |
| `--amount` | `10000` | 金額門檻 |
| `--pct` | `20` | 百分比門檻 |
| `--months` | `6` | 用之前幾多個月計平均 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def num(series)`（第 106 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 121 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 133 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 173 行）
- 函式 `def main()`（第 210 行）

## 執行方式
```powershell
python store/tax_finance/expense_flux_review.py --data <值> --month <值>
```

---

## 常用財務比率快速計算器

- **檔案路徑**：`store/tax_finance/financial_ratios.py`
- **分類**：💰 稅務 / 財務
- **規模**：43 行 · 1736 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入基本財務數字（流動資產、流動負債、存貨、營收、毛利、純利、總資產、權益），即時計算流動比率、速動比率、毛利率、淨利率、ROA、ROE 同負債權益比。

> **程式碼內註解（Docstring）**：
> 常用財務比率快速計算器
> 依賴：標準庫

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--ca` | `500000` | - |
| `--cl` | `250000` | - |
| `--inv` | `80000` | - |
| `--rev` | `1200000` | - |
| `--gp` | `480000` | - |
| `--np` | `180000` | - |
| `--ta` | `900000` | - |
| `--eq` | `550000` | - |

## 程式結構
- 函式 `def safe_div(a, b)`（第 8 行）
- 函式 `def fmt(val, pct, suffix)`（第 12 行）
- 函式 `def main()`（第 18 行）

## 執行方式
```powershell
python store/tax_finance/financial_ratios.py --ca <值> --cl <值>
```

---

## 外幣餘額月底匯率重估 (FX Revaluation)

- **檔案路徑**：`store/tax_finance/fx_revaluation.py`
- **分類**：💰 稅務 / 財務
- **規模**：111 行 · 5285 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
套用月底收市匯率計算港幣等值與未實現匯兌損益。

> **程式碼內註解（Docstring）**：
> Month-end FX revaluation of foreign-currency balances (covers py_acc_06).
> 
> Input : 1. balances file (Excel/CSV): Account, Currency, FCY Balance, Book HKD
>            (signed: Dr +, Cr -)
>         2. rates file (Excel/CSV): Currency, Rate   (HKD per 1 unit, month-end close)
>            or give rates on the command line: --rate USD=7.78 --rate EUR=8.45
> Output: Excel with
>           "Revaluation" - each account: rate, revalued HKD, unrealised gain/(loss)
>           "By currency" - totals per currency
>           "Journal"     - suggested entry: each account Dr/Cr the difference,
>                           contra to the FX gain/loss account (--gl-account)
>         HKD balances use rate 1; missing rates are flagged "NO RATE".
> 
> Example
>     python fx_revaluation.py --balances fx_bal.xlsx --rates rates.xlsx --period 2026-12
>     python fx_revaluation.py --balances fx_bal.xlsx --rate USD=7.7810 --rate RMB=1.0702
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--balances`，必須）
- 借方正數、貸方負數

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Currency | 必填 | `--ccy-col` |
| FCY Balance | 必填 | `--fcy-col` |
| Book HKD | 必填 | `--book-col` |

**2. 第一張工作表（名稱任意）**（參數 `--rates`，同其他來源揀一樣）
- 每 1 外幣兌 HKD；唔用檔案可以改用 --rate

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Currency | 必填 | `--ccy-col` |
| Rate | 必填 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `by_ccy.to_excel()` 輸出報表或檔案
- `journal.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `rev.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--balances` | `-` | - |
| `--rates` | `-` | file with Currency, Rate |
| `--rate` | `-` | CCY=rate, can repeat |
| `--acct-col` | `Account` | - |
| `--ccy-col` | `Currency` | - |
| `--fcy-col` | `FCY Balance` | - |
| `--book-col` | `Book HKD` | - |
| `--base` | `HKD` | - |
| `--gl-account` | `Unrealised FX gain/loss` | - |
| `--period` | `-` | - |
| `--out` | `FX_Revaluation.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 30 行）
- 函式 `def main()`（第 37 行）

## 執行方式
```powershell
python store/tax_finance/fx_revaluation.py --balances <值> --rates <值>
```

---

## 香港利得稅（兩級制 8.25% / 16.5%）試算表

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

---

## 香港薪俸稅 (Salaries Tax) 標準/累進稅試算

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

---

## IFRS 16 租賃負債與使用權資產攤銷表

- **檔案路徑**：`store/tax_finance/ifrs16_lease_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：170 行 · 8852 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按租期與折現率自動計出每月利息、本金償還與 ROU 折舊表。

> **程式碼內註解（Docstring）**：
> IFRS 16 租賃負債與使用權資產攤銷表 (covers py2_acc_01)
> 
> Builds the lease liability and right-of-use (ROU) asset schedule for one lease.
> 
> Input : command-line lease terms (no input file needed)
>           --payment   fixed payment per period (HKD)
>           --months    lease term in months
>           --rate      annual discount rate (incremental borrowing rate), e.g. 5 for 5%
>           --start     commencement date YYYY-MM-DD
>           --timing    arrears (paid at month end, default) or advance (paid at month start)
>           --idc       initial direct costs added to ROU (optional)
>           --prepaid   lease payments made before commencement, added to ROU (optional)
>           --incentive lease incentives received, deducted from ROU (optional)
>         Monthly rate = annual rate / 12 (use --effective for (1+r)^(1/12)-1).
> Output: Excel with
>           "Summary"   initial liability, initial ROU, total interest, total depreciation
>           "Liability" month, opening, interest, payment, closing
>           "ROU"       month, opening NBV, depreciation (straight-line over term), closing NBV
>           "Journal"   initial recognition entry + monthly entries summarised by year
>         The last period's interest is adjusted so the liability ends at exactly 0.00.
> 
> Example
>     python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01
>     python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01 --timing advance --idc 20000 --out lease_shop.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payment` | `-` | - |
| `--months` | `-` | - |
| `--rate` | `-` | annual %%, e.g. 5 |
| `--start` | `-` | YYYY-MM-DD |
| `--timing` | `arrears` | - |
| `--idc` | `0.0` | - |
| `--prepaid` | `0.0` | - |
| `--incentive` | `0.0` | - |
| `--effective` | `-` | monthly rate = (1+r)^(1/12)-1 |
| `--out` | `ifrs16_schedule.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def add_months(d, n)`（第 74 行）
- 函式 `def build(payment, months, annual_rate, start, timing, idc, prepaid, incentive, effective)`（第 79 行）
- 函式 `def main()`（第 120 行）

## 執行方式
```powershell
python store/tax_finance/ifrs16_lease_schedule.py --payment <值> --months <值>
```

---

## 存貨成本計算器 (FIFO / 加權平均)

- **檔案路徑**：`store/tax_finance/inventory_costing.py`
- **分類**：💰 稅務 / 財務
- **規模**：156 行 · 8092 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取進出貨紀錄自動計出期末存貨成本與銷貨成本 (COGS)。

> **程式碼內註解（Docstring）**：
> 存貨成本計算器 FIFO / 加權平均 (covers py2_acc_02)
> 
> Input : stock movement file (Excel/CSV), one row per movement, columns
>           Date, Item, Type (IN / OUT), Qty, Unit Cost (needed on IN rows only)
>         Column names can be changed with --date-col, --item-col, --type-col,
>         --qty-col, --cost-col. Rows are processed in date order (file order
>         within the same date). An opening balance is an IN row dated first.
> Output: Excel with
>           "Movements" each OUT row costed (COGS) and running balance per item
>           "Closing"   closing qty, closing value, unit cost per item
>           "COGS"      total COGS per item
>           "Layers"    FIFO layers left at the end (FIFO only)
>           "Errors"    OUT rows that took more than the stock on hand
> Methods: fifo (first in, first out) or wavg (perpetual moving weighted average).
> 
> Example
>     python inventory_costing.py --input stock_moves.xlsx --method fifo
>     python inventory_costing.py --input stock_moves.csv --method wavg --out cogs_wavg.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Type＝IN / OUT；Unit Cost 只 IN 列要填

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | `--date-col` |
| Item | 必填 | `--item-col` |
| Type | 必填 | `--type-col` |
| Qty | 必填 | `--qty-col` |
| Unit Cost | 必填 | `--cost-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--method` | `fifo` | - |
| `--date-col` | `Date` | - |
| `--item-col` | `Item` | - |
| `--type-col` | `Type` | - |
| `--qty-col` | `Qty` | - |
| `--cost-col` | `Unit Cost` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 35 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 63 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 74 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def main()`（第 83 行）

## 執行方式
```powershell
python store/tax_finance/inventory_costing.py --input <值> --method <值>
```

---

## Journal Entry (JE) 借貸平衡檢查

- **檔案路徑**：`store/tax_finance/je_balance_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：103 行 · 4661 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按傳票編號分組核對 Debit 是否等於 Credit，標出不平衡單號。

> **程式碼內註解（Docstring）**：
> Journal entry Debit = Credit check per voucher (covers py_acc_05).
> 
> Input : ERP journal export (Excel/CSV). Either
>           * separate Debit and Credit columns (default: Debit, Credit), or
>           * one signed amount column: --amount-col Amount (Dr +, Cr -)
>         grouped by the voucher / journal number (default column: Journal No).
> Output: Excel with
>           "Unbalanced"  - journals where Dr <> Cr, with the difference
>           "Summary"     - every journal: lines, total Dr, total Cr, diff, status
>           "Lines"       - all lines with the journal status added
> 
> Example
>     python je_balance_check.py --input je_dec.xlsx
>     python je_balance_check.py --input gl.csv --journal-col Voucher --amount-col Amount
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- 只有一欄正負金額就填 --amount-col，唔使 Debit、Credit

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Journal No | 必填 | `--journal-col` |
| Debit | 必填 | `--debit-col` |
| Credit | 必填 | `--credit-col` |
| （你用 --amount-col 填嘅欄名） | 可選 | `--amount-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `bad.to_excel()` 輸出報表或檔案
- `lines.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `s.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--journal-col` | `Journal No` | - |
| `--debit-col` | `Debit` | - |
| `--credit-col` | `Credit` | - |
| `--amount-col` | `-` | use one signed amount column instead of Debit/Credit |
| `--tolerance` | `0.005` | - |
| `--out` | `JE_Balance_Check.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 28 行）
- 函式 `def main()`（第 35 行）

## 執行方式
```powershell
python store/tax_finance/je_balance_check.py --input <值> --sheet <值>
```

---

## 應計薪金與年假撥備計算 (Leave Provision)

- **檔案路徑**：`store/tax_finance/leave_provision.py`
- **分類**：💰 稅務 / 財務
- **規模**：118 行 · 6066 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按員工未放年假日數與日薪自動計算年末年假撥備額。

> **程式碼內註解（Docstring）**：
> 應計薪金與年假撥備計算 Leave Provision (covers py2_acc_03)
> 
> Input : employee file (Excel/CSV) with columns
>           Employee, Unused Days, Monthly Salary
>         Optional column "Daily Rate" overrides the calculated daily rate
>         (use it when you already have the 12-month average daily wage that the
>         Employment Ordinance uses for annual leave pay).
>         Daily rate = Monthly Salary x 12 / --divisor (default 365).
> Output: Excel with "Provision" (daily rate, provision per employee), "Summary"
>         (total, opening provision if given, movement) and "Check" (rows with
>         negative days, missing salary, or days above --max-days).
>         --opening gives last period's provision so the movement entry is shown:
>           Dr Staff cost - leave pay / Cr Accrued leave pay (or the reverse).
> 
> Example
>     python leave_provision.py --input leave.xlsx --as-at 2026-12-31
>     python leave_provision.py --input leave.xlsx --divisor 260 --opening 85000 --max-days 30
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| Unused Days | 必填 | `--days-col` |
| Monthly Salary | 必填 | `--salary-col` |
| Daily Rate | 可選 | `--rate-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--emp-col` | `Employee` | - |
| `--days-col` | `Unused Days` | - |
| `--salary-col` | `Monthly Salary` | - |
| `--rate-col` | `Daily Rate` | - |
| `--divisor` | `365` | days per year for daily rate (365 / 260 / 313) |
| `--opening` | `-` | provision at last period end |
| `--max-days` | `40` | - |
| `--as-at` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 28 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 33 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 61 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def main()`（第 72 行）

## 執行方式
```powershell
python store/tax_finance/leave_provision.py --input <值> --emp-col <值>
```

---

## 簡易記帳 SQLite CLI / CSV 雙向同步

- **檔案路徑**：`store/tax_finance/ledger_cli.py`
- **分類**：💰 稅務 / 財務
- **規模**：180 行 · 7972 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
維護個人/小公司收支資料庫，支援隨時匯出月結 CSV。

> **程式碼內註解（Docstring）**：
> Simple income / expense ledger in SQLite with CSV import / export (covers py_db_10).
> 
> For personal or small-company bookkeeping from the command line.
> Commands
>     add       --date 2026-12-05 --type expense --category Rent --amount 15000 --desc "Dec rent" [--account Bank]
>     list      [--month 2026-12] [--category Rent]
>     delete    --id 12                      (asks for confirmation; use --yes to skip)
>     summary   [--month 2026-12 | --year 2026]   income / expense by category, net
>     export    --month 2026-12 --out ledger_2026_12.csv   (UTF-8 BOM, opens in Excel)
>     import    --csv bank_or_old_ledger.csv  (columns: date,type,category,amount,description[,account])
>               duplicates (same date, type, category, amount, description) are skipped
> Data is in ledger.db (or --db). Amounts are stored in cents (integers) so
> totals never have floating-point rounding errors.
> 
> Examples
>     python ledger_cli.py add --date 2026-12-01 --type income --category Fees --amount 38000 --desc "Client A"
>     python ledger_cli.py summary --year 2026
>     python ledger_cli.py export --month 2026-12 --out 2026_12.csv
> 
> Dependencies: sqlite3, csv (standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--csv`，必須）
- 只有 import 先需要，只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| date | 必填 | - |
| amount | 必填 | - |
| type | 可選 | - |
| category | 可選 | - |
| description | 可選 | - |
| account | 可選 | - |

**2. 唔係工作表**（參數 `--db`，可選）
- SQLite 帳簿，第一次用會自動建立

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `decimal`, `sqlite3`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--db` | `ledger.db` | - |
| `--date` | `-` | - |
| `--type` | `-` | - |
| `--category` | `-` | - |
| `--amount` | `-` | - |
| `--desc` | `-` | - |
| `--account` | `-` | - |
| `--month` | `-` | - |
| `--category` | `-` | - |
| `--id` | `-` | - |
| `--yes` | `-` | - |
| `--month` | `-` | - |
| `--year` | `-` | - |
| `--month` | `-` | - |
| `--year` | `-` | - |
| `--out` | `-` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def cents(x)`（第 45 行）
- 函式 `def money(c)`（第 49 行）
- 函式 `def check_date(s)`（第 53 行）
- 函式 `def period_filter(a)`（第 62 行）
- 函式 `def main()`（第 70 行）

## 自動檢查注意點
- ⚠️ 使用咗 `input()` 等待鍵盤輸入，喺網頁執行時可能會逾時，建議改用 `argparse` 參數。

## 執行方式
```powershell
python store/tax_finance/ledger_cli.py --db <值> --date <值>
```

---

## 貸款還款表與提早還款比較

- **檔案路徑**：`store/tax_finance/loan_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：143 行 · 7037 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按本金、利率同年期產生還款表，比較額外還款後節省利息同縮短期數。

> **程式碼內註解（Docstring）**：
> 貸款還款表與提早還款比較 (covers n300_py_146)
> 
> 按本金、利率同年期產生還款表，比較額外還款後節省利息同縮短期數。
> 
> Input :
>     --principal  本金（必填）
>     --rate       年利率（百分比），例如 4.5（必填）
>     --years      年期（必填）
>     --start      首次還款日（預設 2026-01-31）
>     --extra      每月額外還款（預設 0）
>     --lump       一次過額外還款（預設 0）
>     --lump-at    第幾期做一次過還款（預設 12）
> Output:
>     Loan_Schedule.xlsx，工作表：Compare、Original、With Extra；每月等額還款，尾期會調整捨入差額
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python loan_schedule.py --principal principal --rate rate --years years
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--principal` | `-` | 本金（必填） |
| `--rate` | `-` | 年利率（百分比），例如 4.5（必填） |
| `--years` | `-` | 年期（必填） |
| `--start` | `2026-01-31` | 首次還款日 |
| `--extra` | `0` | 每月額外還款 |
| `--lump` | `0` | 一次過額外還款 |
| `--lump-at` | `12` | 第幾期做一次過還款 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 32 行）
- 函式 `def out_path(out, src, name)`（第 37 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 49 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 89 行）
- 函式 `def main()`（第 123 行）

## 執行方式
```powershell
python store/tax_finance/loan_schedule.py --principal <值> --rate <值>
```

---

## 固定資產遷移核對工具

- **檔案路徑**：`store/tax_finance/mig_fixed_assets.py`
- **分類**：💰 稅務 / 財務
- **規模**：248 行 · 12081 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較成本、累計折舊、剩餘年期同帳面淨值，並試算遷移後首月折舊。

> **程式碼內註解（Docstring）**：
> 固定資產遷移核對工具 (covers n300_py_065)
> 
> 比較成本、累計折舊、剩餘年期同帳面淨值，並試算遷移後首月折舊。
> 
> Input :
>     --old        舊系統固定資產表，欄位：Asset、Cost、Acc Dep、Remaining Months，可加 NBV、Residual、Class（必填）
>     --new        新系統固定資產表，欄位同上，可加 First Dep（系統首月折舊）（必填）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Fixed_Asset_Check.xlsx，工作表：Differences、First Month Dep（直線法）、By Class
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_fixed_assets.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Asset | 必填 | - |
| Cost | 必填 | - |
| Acc Dep | 必填 | - |
| Remaining Months | 必填 | - |
| NBV | 可選 | - |
| Residual | 可選 | - |
| Class | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Asset | 必填 | - |
| Cost | 必填 | - |
| Acc Dep | 必填 | - |
| Remaining Months | 必填 | - |
| NBV | 可選 | - |
| Residual | 可選 | - |
| Class | 可選 | - |
| First Dep | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Asset=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統固定資產表，欄位：Asset、Cost、Acc Dep、Remaining Months，可加 NBV、Residual、Class（必填） |
| `--new` | `-` | 新系統固定資產表，欄位同上，可加 First Dep（系統首月折舊）（必填） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 100 行）
- 函式 `def num(series)`（第 104 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 171 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 176 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 190 行）
- 函式 `def main()`（第 230 行）

## 執行方式
```powershell
python store/tax_finance/mig_fixed_assets.py --old <值> --new <值>
```

---

## 庫存數量與成本遷移核對

- **檔案路徑**：`store/tax_finance/mig_inventory.py`
- **分類**：💰 稅務 / 財務
- **規模**：244 行 · 11645 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按倉庫、產品同批號比較數量、單位成本同總值，列出負庫存同零成本項目。

> **程式碼內註解（Docstring）**：
> 庫存數量與成本遷移核對 (covers n300_py_066)
> 
> 按倉庫、產品同批號比較數量、單位成本同總值，列出負庫存同零成本項目。
> 
> Input :
>     --old        舊系統庫存表，欄位：Warehouse、Item、Qty、Unit Cost，可加 Batch、Value（必填）
>     --new        新系統庫存表，欄位同上（必填）
>     --xref       產品對照表，欄位：Old Item、New Item（編號冇改就留空）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Inventory_Check.xlsx，工作表：Check、By Warehouse、Exceptions（負庫存同零成本）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_inventory.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Warehouse | 必填 | - |
| Item | 必填 | - |
| Qty | 必填 | - |
| Unit Cost | 必填 | - |
| Batch | 可選 | - |
| Value | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Warehouse | 必填 | - |
| Item | 必填 | - |
| Qty | 必填 | - |
| Unit Cost | 必填 | - |
| Batch | 可選 | - |
| Value | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--xref`，可選）
- 產品對照表，欄位：Old Item、New Item（編號冇改就留空）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old Item | 必填 | - |
| New Item | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Warehouse=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統庫存表，欄位：Warehouse、Item、Qty、Unit Cost，可加 Batch、Value（必填） |
| `--new` | `-` | 新系統庫存表，欄位同上（必填） |
| `--xref` | `-` | 產品對照表，欄位：Old Item、New Item（編號冇改就留空） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 120 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 132 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 172 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 177 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def run(a)`（第 191 行）
- 函式 `def main()`（第 225 行）

## 執行方式
```powershell
python store/tax_finance/mig_inventory.py --old <值> --new <值>
```

---

## 未清 AR / AP 項目遷移核對

- **檔案路徑**：`store/tax_finance/mig_open_items.py`
- **分類**：💰 稅務 / 財務
- **規模**：291 行 · 13767 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
逐張未清單據比較原額、餘額、到期日同幣別，並核對總額是否等於總帳控制科目。

> **程式碼內註解（Docstring）**：
> 未清 AR / AP 項目遷移核對 (covers n300_py_064)
> 
> 逐張未清單據比較原額、餘額、到期日同幣別，並核對總額是否等於總帳控制科目。
> 
> Input :
>     --old        舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填）
>     --new        新系統未清單據表，欄位同上（必填）
>     --gl         新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Open_Items_Check.xlsx，工作表：Differences、Totals、Control Account
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_open_items.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Open Amount | 必填 | - |
| Party | 可選 | - |
| Amount | 可選 | 金額 |
| Due Date | 可選 | 到期日 |
| Currency | 可選 | 幣別、貨幣 |
| Account | 可選 | 科目、科目編號 |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Open Amount | 必填 | - |
| Party | 可選 | - |
| Amount | 可選 | 金額 |
| Due Date | 可選 | 到期日 |
| Currency | 可選 | 幣別、貨幣 |
| Account | 可選 | 科目、科目編號 |

**3. 第一張工作表（名稱任意）**（參數 `--gl`，可選）
- 新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填） |
| `--new` | `-` | 新系統未清單據表，欄位同上（必填） |
| `--gl` | `-` | 新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 185 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def same(x, y, tol)`（第 191 行） — 兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。
- 函式 `def show(v)`（第 207 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 212 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def sums(d, cols, amount)`（第 226 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 239 行）
- 函式 `def main()`（第 272 行）

## 執行方式
```powershell
python store/tax_finance/mig_open_items.py --old <值> --new <值>
```

---

## 期初餘額遷移核對 (GL Opening Balance)

- **檔案路徑**：`store/tax_finance/mig_opening_balance.py`
- **分類**：💰 稅務 / 財務
- **規模**：246 行 · 11570 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按公司、科目、幣別比較舊系統期末同新系統期初，差額超出容忍值就標示。

> **程式碼內註解（Docstring）**：
> 期初餘額遷移核對 (GL Opening Balance) (covers n300_py_063)
> 
> 按公司、科目、幣別比較舊系統期末同新系統期初，差額超出容忍值就標示。
> 
> Input :
>     --old        舊系統期末餘額表，欄位：Account、Amount，可加 Company、Currency（必填）
>     --new        新系統期初餘額表，欄位同上（必填）
>     --xref       科目對照表，欄位：Old Account、New Account（科目冇改就留空）
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Opening_Balance_Check.xlsx，工作表：Check、Company Total、Unmapped
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python mig_opening_balance.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |
| Company | 可選 | 公司 |
| Currency | 可選 | 幣別、貨幣 |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Amount | 必填 | 金額 |
| Company | 可選 | 公司 |
| Currency | 可選 | 幣別、貨幣 |

**3. 第一張工作表（名稱任意）**（參數 `--xref`，可選）
- 科目對照表，欄位：Old Account、New Account（科目冇改就留空）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Old Account | 必填 | - |
| New Account | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Account=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統期末餘額表，欄位：Account、Amount，可加 Company、Currency（必填） |
| `--new` | `-` | 新系統期初餘額表，欄位同上（必填） |
| `--xref` | `-` | 科目對照表，欄位：Old Account、New Account（科目冇改就留空） |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 120 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 132 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def show(v)`（第 172 行） — 報告用文字：日期只顯示日子。
- 函式 `def keyed(d, cols, name)`（第 177 行） — 用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。
- 函式 `def sums(d, cols, amount)`（第 191 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 204 行）
- 函式 `def main()`（第 227 行）

## 執行方式
```powershell
python store/tax_finance/mig_opening_balance.py --old <值> --new <值>
```

---

## 香港薪資與強積金 (MPF) 供款自動核對

- **檔案路徑**：`store/tax_finance/mpf_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：140 行 · 5531 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據員工月薪自動計出 5% 僱主/僱員 MPF 供款（自動套用 $7,100 下限及 $30,000 上限），並與現有 Payroll 表比對有冇計錯。

> **程式碼內註解（Docstring）**：
> HK MPF mandatory contribution check for monthly payroll (covers idea_mpf_payroll).
> 
> Rules used (MPFA website, checked Dec 2026 - change the constants if the
> levels are revised):
>     relevant income (RI) minimum 7,100 / maximum 30,000 per month, rate 5%
>     Employer (ER): 5% x min(RI, 30,000) - payable even when RI < 7,100
>     Employee (EE): 0 when RI < 7,100, else 5% x min(RI, 30,000)  (max 1,500 each)
>     EE contribution holiday: first 30 days of employment + rest of that wage
>     period (calendar month assumed) -> expected EE = 0.
> Not handled (flagged "CHECK"): part-month pro-rata levels, non-monthly
> wage periods, voluntary contributions.
> 
> Input : payroll Excel/CSV with employee, relevant income, ER and EE as booked,
>         optional employment start date.
> Output: Excel copy with Expected ER / EE, differences and notes; sheet
>         "Differences" lists only the rows that do not agree.
> 
> Example
>     python mpf_check.py --input payroll_2026_12.xlsx --month 2026-12
> 
> Default columns (change with options): Employee, RI, ER, EE, Start Date
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee | 必填 | `--emp-col` |
| RI | 必填 | `--ri-col` |
| ER | 必填 | `--er-col` |
| EE | 必填 | `--ee-col` |
| Start Date | 可選 | `--start-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `bad.to_excel()` 輸出報表或檔案
- `out_df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--month` | `-` | payroll month yyyy-mm |
| `--emp-col` | `Employee` | - |
| `--ri-col` | `RI` | - |
| `--er-col` | `ER` | - |
| `--ee-col` | `EE` | - |
| `--start-col` | `Start Date` | optional; ignored if missing |
| `--out` | `-` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 40 行）
- 函式 `def num(v)`（第 47 行）
- 函式 `def expected(ri, start, p_start, p_end)`（第 52 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/tax_finance/mpf_check.py --input <值> --sheet <值>
```

---

## 並行運行每日結果比較 (Parallel Run)

- **檔案路徑**：`store/tax_finance/parallel_run_compare.py`
- **分類**：💰 稅務 / 財務
- **規模**：258 行 · 12000 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
逐日比較舊新系統交易數、金額同重要報表，將已解釋時差同真正差異分開。

> **程式碼內註解（Docstring）**：
> 並行運行每日結果比較 (Parallel Run) (covers n300_py_075)
> 
> 逐日比較舊新系統交易數、金額同重要報表，將已解釋時差同真正差異分開。
> 
> Input :
>     --old        舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填）
>     --new        新系統每日結果表，欄位同上（必填）
>     --explained  已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason
>     --tol        容忍差額（預設 0.01）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Parallel_Run.xlsx，工作表：Daily、By Report、Unexplained
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python parallel_run_compare.py --old old.xlsx --new new.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--old`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Count | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--new`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Count | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--explained`，可選）
- Amount＝新減舊

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |
| Report | 必填 | - |
| Amount | 必填 | 金額 |
| Reason | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Date=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | 舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填） |
| `--new` | `-` | 新系統每日結果表，欄位同上（必填） |
| `--explained` | `-` | 已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason |
| `--tol` | `0.01` | 容忍差額 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def sums(d, cols, amount)`（第 185 行） — 按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。
- 函式 `def run(a)`（第 198 行）
- 函式 `def main()`（第 239 行）

## 執行方式
```powershell
python store/tax_finance/parallel_run_compare.py --old <值> --new <值>
```

---

## 付款分拆避開審批上限偵測

- **檔案路徑**：`store/tax_finance/payment_split_detect.py`
- **分類**：💰 稅務 / 財務
- **規模**：235 行 · 11582 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出同一供應商短時間內多筆貼近審批上限嘅付款，合計後列作覆核清單。

> **程式碼內註解（Docstring）**：
> 付款分拆避開審批上限偵測 (covers n300_py_141)
> 
> 搵出同一供應商短時間內多筆貼近審批上限嘅付款，合計後列作覆核清單。
> 
> Input :
>     --payments   付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填）
>     --limit      審批上限金額（必填）
>     --near       達到上限幾多百分比就當貼近（預設 80）
>     --days       幾多日內當作短時間（預設 7）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Split_Payments.xlsx，工作表：Groups、Details、Just Below；只作覆核，唔代表違規
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python payment_split_detect.py --payments payments.xlsx --limit limit
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payments`，必須）
- 付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | 供應商 |
| Date | 必填 | 日期 |
| Amount | 必填 | 金額 |
| Document | 可選 | - |
| Approver | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**唔同名點算**：欄名唔同：填 --map，例如 Vendor=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payments` | `-` | 付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填） |
| `--limit` | `-` | 審批上限金額（必填） |
| `--near` | `80` | 達到上限幾多百分比就當貼近 |
| `--days` | `7` | 幾多日內當作短時間 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def num(series)`（第 105 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 120 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 133 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 145 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 185 行）
- 函式 `def main()`（第 216 行）

## 執行方式
```powershell
python store/tax_finance/payment_split_detect.py --payments <值> --limit <值>
```

---

## Word 薪資單 (Payslip) 批量個人化生成

- **檔案路徑**：`store/tax_finance/payslip_generator.py`
- **分類**：💰 稅務 / 財務
- **規模**：157 行 · 7692 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取 Payroll Excel 逐個員工生成獨立加密或標準 Word 糧單。

> **程式碼內註解（Docstring）**：
> Word 薪資單 Payslip 批量個人化生成 (covers py2_doc_10)
> 
> Input : --payroll Excel/CSV, one row per employee. Required columns:
>           Employee ID, Name, Basic Salary
>         Optional columns (shown when present and not zero):
>           Position, Department, Pay Period, Pay Date, Bank Account (only the
>           last 4 digits are printed), Allowance, Overtime, Commission, Bonus,
>           Other Earnings, Employee MPF, Leave Deduction, Other Deductions,
>           Employer MPF (shown for information), Annual Leave Balance
>         Any other column whose name starts with "+ " is added as an earning
>         and "- " as a deduction, e.g. "+ Travel Allowance", "- Advance Repaid".
>         Net Pay = earnings - deductions, rounded to 2 decimals. If the file has
>         its own "Net Pay" column, the two are compared and differences listed.
> Output: one .docx per employee in --out-dir (default "payslips"), named
>         <Pay Period>_<Employee ID>_<Name>.docx, plus payslip_check.csv.
>         Each payslip has the company name, "PRIVATE AND CONFIDENTIAL", the
>         employee details, an earnings / deductions table and net pay.
>         About passwords: python-docx cannot encrypt a Word file. To protect the
>         files, use Word's File > Info > Protect Document > Encrypt with Password,
>         or send them through your company's secure channel.
> 
> Example
>     python payslip_generator.py --payroll payroll_2026_12.xlsx --company "ABC Limited" --period "December 2026"
>     python payslip_generator.py --payroll payroll.csv --company "ABC Limited" --only E003,E007
> 
> Dependencies: python-docx, pandas (openpyxl to read Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payroll`，必須）
- 「+ 」開頭嘅欄當收入、「- 」開頭當扣款

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Employee ID | 必填 | - |
| Name | 必填 | - |
| Basic Salary | 必填 | - |
| Position | 可選 | - |
| Department | 可選 | - |
| Pay Period | 可選 | - |
| Pay Date | 可選 | - |
| Bank Account | 可選 | - |
| Allowance | 可選 | - |
| Overtime | 可選 | - |
| Commission | 可選 | - |
| Bonus | 可選 | - |
| Other Earnings | 可選 | - |
| Employee MPF | 可選 | - |
| Leave Deduction | 可選 | - |
| Other Deductions | 可選 | - |
| Employer MPF | 可選 | - |
| Annual Leave Balance | 可選 | - |
| Net Pay | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payroll` | `-` | - |
| `--company` | `-` | - |
| `--period` | `-` | shown when the file has no Pay Period column |
| `--only` | `-` | comma list of Employee IDs |
| `--out-dir` | `payslips` | - |

## 程式結構
- 函式 `def num(v)`（第 44 行）
- 函式 `def text(v)`（第 49 行）
- 函式 `def money_row(t, label, amount, bold)`（第 53 行）
- 函式 `def main()`（第 63 行）

## 執行方式
```powershell
python store/tax_finance/payslip_generator.py --payroll <值> --company <值>
```

---

## 損益表同比 / 環比變動分析 (YoY / MoM)

- **檔案路徑**：`store/tax_finance/pl_yoy_mom.py`
- **分類**：💰 稅務 / 財務
- **規模**：130 行 · 6131 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
自動計算各費用項目嘅月度與年度增減金額及百分比。

> **程式碼內註解（Docstring）**：
> 損益表同比 / 環比變動分析 YoY / MoM (covers py2_acc_07)
> 
> Input : P&L by month (Excel/CSV), either
>           long format: Account, Period (YYYY-MM or a date), Amount
>           wide format: Account + one column per month (headers like 2026-11, Nov-2026)
>         --period chooses the month to analyse (default: latest in the file).
> Output: Excel "Variance": for each account
>           current month, prior month, MoM change and %,
>           same month last year, YoY change and %,
>           year-to-date this year vs YTD last year;
>         rows where |%| > --pct and |change| > --amt are flagged "REVIEW".
>         "Flagged" lists only those rows.
> 
> Example
>     python pl_yoy_mom.py --input pl_monthly.xlsx
>     python pl_yoy_mom.py --input pl_long.csv --period 2026-11 --pct 15 --amt 10000
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- 直表：Account、Period、Amount；橫表：Account 加每月一欄，例如 2026-11

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--account-col` |
| Period | 可選 | `--period-col` |
| Amount | 可選 | `--amt-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--account-col` | `Account` | - |
| `--period-col` | `Period` | - |
| `--amt-col` | `Amount` | - |
| `--period` | `-` | YYYY-MM to analyse (default latest) |
| `--pct` | `20` | - |
| `--amt` | `5000` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 27 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 32 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 60 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_period(x)`（第 71 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/tax_finance/pl_yoy_mom.py --input <值> --account-col <值>
```

---

## 預付費用 (Prepayment) 攤銷時間表

- **檔案路徑**：`store/tax_finance/prepayment_schedule.py`
- **分類**：💰 稅務 / 財務
- **規模**：131 行 · 5658 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按起止日期自動拆出每月攤銷金額與剩餘餘額表。

> **程式碼內註解（Docstring）**：
> Prepayment amortisation schedule (covers py_acc_04).
> 
> Input : Excel/CSV of prepayments with columns
>           Item, Amount, Start, End
>         (End = last day of the service period, e.g. a 1-year insurance
>          policy 2026-07-01 to 2027-06-30)
> Output: Excel with
>           "Schedule"  - one row per item, one column per month (amortisation),
>                         plus Total and Check (Amount - Total = 0)
>           "Balances"  - remaining prepaid balance at each month end
>           "Journal"   - month-by-month Dr Expense / Cr Prepayment totals
> 
> Methods (--method)
>     monthly : equal amount per month, months counted from the start month
>               to the end month inclusive (common practice) - default
>     daily   : amount spread by days in each month (exact pro-rata)
> The last month takes the rounding difference so each row totals exactly.
> 
> Example
>     python prepayment_schedule.py --input prepay.xlsx
>     python prepayment_schedule.py --input prepay.xlsx --method daily --from 2026-04 --to 2027-03
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--input`，必須）
- End＝服務期最後一日

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Item | 必填 | `--item-col` |
| Amount | 必填 | `--amt-col` |
| Start | 必填 | `--start-col` |
| End | 必填 | `--end-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `journal.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--sheet` | `-` | - |
| `--item-col` | `Item` | - |
| `--amt-col` | `Amount` | - |
| `--start-col` | `Start` | - |
| `--end-col` | `End` | - |
| `--method` | `monthly` | - |
| `--from` | `-` | first month to show, yyyy-mm |
| `--to` | `-` | last month to show, yyyy-mm |
| `--out` | `Prepayment_Schedule.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 35 行）
- 函式 `def allocate(amount, start, end, method)`（第 42 行）
- 函式 `def main()`（第 58 行）

## 執行方式
```powershell
python store/tax_finance/prepayment_schedule.py --input <值> --sheet <值>
```

---

## Trial Balance 一鍵映射至 P&L / BS

- **檔案路徑**：`store/tax_finance/tb_to_financials.py`
- **分類**：💰 稅務 / 財務
- **規模**：142 行 · 6600 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據科目對照表 (Mapping Table) 將 TB 自動匯總成財務報表。

> **程式碼內註解（Docstring）**：
> Trial Balance -> P&L and Balance Sheet using a mapping table (covers py_acc_10).
> 
> Input : 1. TB (Excel/CSV): Account, Name, Balance  (Dr +, Cr -)
>            or Debit / Credit columns: --debit-col Debit --credit-col Credit
>         2. Mapping (Excel/CSV): Account, Statement (PL / BS), Line, Order
>            - Line  = caption, e.g. "Revenue", "Staff costs", "Trade receivables"
>            - Order = sort order of the caption on the statement (number)
>            A mapping row may use a range: Account "4000-4999" covers all
>            numeric accounts in that range (exact codes win over ranges).
> Output: Excel with
>            "P&L"           captions with amounts (income shown positive) and
>                            Profit / (loss) for the period
>            "Balance Sheet" captions, Net assets, Equity incl. current profit
>            "Mapped TB"     every TB line with its caption
>            "Unmapped"      TB accounts with no mapping (fix these first!)
> Checks printed: TB total = 0, BS balances after adding P&L.
> 
> Example
>     python tb_to_financials.py --tb tb_dec.xlsx --map coa_mapping.xlsx --title "ABC Ltd FY2026"
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--tb`，必須）
- 借方正數；分開借貸兩欄就填 --debit-col、--credit-col，唔使 Balance

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Name | 必填 | `--name-col` |
| Balance | 必填 | `--bal-col` |
| （你用 --debit-col 填嘅欄名） | 可選 | `--debit-col` |
| （你用 --credit-col 填嘅欄名） | 可選 | `--credit-col` |

**2. 第一張工作表（名稱任意）**（參數 `--map`，必須）
- Statement＝PL / BS；Account 可以寫範圍，例如 4000-4999

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | `--acct-col` |
| Statement | 必填 | - |
| Line | 必填 | - |
| Order | 可選 | - |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tb` | `-` | - |
| `--map` | `-` | - |
| `--acct-col` | `Account` | - |
| `--name-col` | `Name` | - |
| `--bal-col` | `Balance` | - |
| `--debit-col` | `-` | - |
| `--credit-col` | `-` | - |
| `--title` | `Financial statements` | - |
| `--out` | `Financials_from_TB.xlsx` | - |

## 程式結構
- 函式 `def read_table(path, sheet)`（第 34 行）
- 函式 `def key(s)`（第 41 行）
- 函式 `def build_lookup(mp)`（第 45 行）
- 函式 `def lookup(acct, exact, ranges)`（第 59 行）
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/tax_finance/tb_to_financials.py --tb <值> --map <值>
```

---

## 信貸額度測試情景資料產生器

- **檔案路徑**：`store/tax_finance/uat_credit_limit_cases.py`
- **分類**：💰 稅務 / 財務
- **規模**：113 行 · 5628 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生剛好到額、超額、過期同凍結客戶情景，每項附預期批核或阻擋結果。

> **程式碼內註解（Docstring）**：
> 信貸額度測試情景資料產生器 (covers n300_py_027)
> 
> 產生剛好到額、超額、過期同凍結客戶情景，每項附預期批核或阻擋結果。
> 
> Input :
>     --limit      信貸額度（預設 100000）
>     --grace      容許超出百分比（預設 0）
>     --overdue-days 逾期幾多日就要阻擋（預設 60）
> Output:
>     UAT_Credit_Limit.xlsx，每個情景附客戶結欠、今次訂單同預期結果
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_credit_limit_cases.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--limit` | `100000` | 信貸額度 |
| `--grace` | `0` | 容許超出百分比 |
| `--overdue-days` | `60` | 逾期幾多日就要阻擋 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/tax_finance/uat_credit_limit_cases.py --limit <值> --grace <值>
```

---

## 付款條款到期日預期結果計算表

- **檔案路徑**：`store/tax_finance/uat_due_date_expected.py`
- **分類**：💰 稅務 / 財務
- **規模**：213 行 · 10534 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按發票日、月結條款同假期順延規則計算預期到期日，供比對系統結果。

> **程式碼內註解（Docstring）**：
> 付款條款到期日預期結果計算表 (covers n300_py_028)
> 
> 按發票日、月結條款同假期順延規則計算預期到期日，供比對系統結果。
> 
> Input :
>     --invoices   發票表，欄位：Invoice、Date、Terms（NET30、EOM30、EOM+1D15、COD），可加 System Due（必填）
>     --holidays   公眾假期表，欄位：Date
>     --roll       遇假期點做：none 不變、next 順延、prev 提前（預設 none）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Due_Date.xlsx，有預期到期日；填咗 System Due 就會同時比較
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_due_date_expected.py --invoices invoices.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--invoices`，必須）
- 發票表，欄位：Invoice、Date、Terms（NET30、EOM30、EOM+1D15、COD），可加 System Due

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Invoice | 必填 | 發票編號、Invoice No |
| Date | 必填 | 日期 |
| Terms | 必填 | - |
| System Due | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--holidays`，可選）
- 公眾假期表，欄位：Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 Invoice=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--invoices` | `-` | 發票表，欄位：Invoice、Date、Terms（NET30、EOM30、EOM+1D15、COD），可加 System Due（必填） |
| `--holidays` | `-` | 公眾假期表，欄位：Date |
| `--roll` | `none` | 遇假期點做：none 不變、next 順延、prev 提前 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 100 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 195 行）

## 執行方式
```powershell
python store/tax_finance/uat_due_date_expected.py --invoices <值> --holidays <值>
```

---

## 折扣與稅額捨入測試資料矩陣

- **檔案路徑**：`store/tax_finance/uat_rounding_matrix.py`
- **分類**：💰 稅務 / 財務
- **規模**：138 行 · 6500 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生容易出現一仙差額嘅數量、單價、折扣同稅率組合，並列出逐行同整單捨入結果。

> **程式碼內註解（Docstring）**：
> 折扣與稅額捨入測試資料矩陣 (covers n300_py_029)
> 
> 產生容易出現一仙差額嘅數量、單價、折扣同稅率組合，並列出逐行同整單捨入結果。
> 
> Input :
>     --tax        稅率（百分比），用 ; 分隔（預設 5;8.25;10）
>     --discount   折扣（百分比），用 ; 分隔（預設 0;3;7.5）
>     --lines      每張單幾多行（預設 3）
>     --count      試算幾多張單去搵差額（預設 200）
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Rounding.xlsx，工作表：Invoices（逐行同整單捨入結果）、Lines
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rounding_matrix.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tax` | `5;8.25;10` | 稅率（百分比），用 ; 分隔 |
| `--discount` | `0;3;7.5` | 折扣（百分比），用 ; 分隔 |
| `--lines` | `3` | 每張單幾多行 |
| `--count` | `200` | 試算幾多張單去搵差額 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 31 行）
- 函式 `def txt(v)`（第 36 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 45 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 50 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 62 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 102 行）
- 函式 `def main()`（第 123 行）

## 執行方式
```powershell
python store/tax_finance/uat_rounding_matrix.py --tax <值> --discount <值>
```

---

## 供應商付款習慣與集中度分析

- **檔案路徑**：`store/tax_finance/vendor_payment_profile.py`
- **分類**：💰 稅務 / 財務
- **規模**：224 行 · 11374 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按供應商計算付款總額、佔比、平均付款日同提早或延遲付款情況。

> **程式碼內註解（Docstring）**：
> 供應商付款習慣與集中度分析 (covers n300_py_142)
> 
> 按供應商計算付款總額、佔比、平均付款日同提早或延遲付款情況。
> 
> Input :
>     --payments   付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填）
>     --top        列出佔總額頭幾多百分比嘅供應商做重點（預設 80）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Vendor_Profile.xlsx，工作表：Vendors、Concentration、By Month
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python vendor_payment_profile.py --payments payments.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--payments`，必須）
- 付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Vendor | 必填 | 供應商 |
| Amount | 必填 | 金額 |
| Payment Date | 必填 | - |
| Due Date | 可選 | 到期日 |
| Invoice Date | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Vendor=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--payments` | `-` | 付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填） |
| `--top` | `80` | 列出佔總額頭幾多百分比嘅供應商做重點 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 118 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 131 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 143 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 183 行）
- 函式 `def main()`（第 207 行）

## 執行方式
```powershell
python store/tax_finance/vendor_payment_profile.py --payments <值> --top <值>
```

---

## 營運資金天數 (DSO DPO DIO) 趨勢

- **檔案路徑**：`store/tax_finance/working_capital_days.py`
- **分類**：💰 稅務 / 財務
- **規模**：224 行 · 10800 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按月計算收款、付款同存貨天數，畫趨勢圖並顯示現金轉換週期。

> **程式碼內註解（Docstring）**：
> 營運資金天數 (DSO DPO DIO) 趨勢 (covers n300_py_144)
> 
> 按月計算收款、付款同存貨天數，畫趨勢圖並顯示現金轉換週期。
> 
> Input :
>     --data       月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）（必填）
>     --months     用最近幾多個月收入同成本計（可以減少季節影響）（預設 3）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Working_Capital.xlsx，工作表：Days（DSO、DPO、DIO、現金轉換週期同趨勢圖）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python working_capital_days.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Period | 必填 | - |
| Revenue | 必填 | - |
| COGS | 必填 | - |
| AR | 必填 | - |
| AP | 必填 | - |
| Inventory | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Period=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 月結表，欄位：Period、Revenue、COGS、AR、AP、Inventory（每列一個月）（必填） |
| `--months` | `3` | 用最近幾多個月收入同成本計（可以減少季節影響） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 100 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 127 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 167 行）
- 函式 `def main()`（第 207 行）

## 執行方式
```powershell
python store/tax_finance/working_capital_days.py --data <值> --months <值>
```

---

## 上市公司公告 / 財報 PDF 連結收集

- **檔案路徑**：`store/web/announcement_pdf_links.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：107 行 · 4550 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開公告標題、日期及 PDF 下載連結成清單。

> **程式碼內註解（Docstring）**：
> Collect announcement titles, dates and PDF links from a public listing page (covers py_scr_03).
> 
> Point it at a public page that lists announcements / reports (a company's
> investor-relations page, a regulator's publication list, a search result
> page you opened in your browser) and it lists every PDF link with:
>     title (link text, or the row text around it), date found in the same
>     row / list item, absolute PDF URL, file name
> --keyword "annual report"  keeps only matching titles
> --next-text "Next"         follows the "Next" link up to --max-pages pages
> Output: announcements.xlsx (or .csv). Nothing is downloaded - use
> web_attachment_downloader.py with the list if you want the files.
> 
> Respect the site's terms: some exchanges' / data vendors' sites forbid
> automated collection - check before use. robots.txt is honoured, 2 s pause
> between pages, no login.
> 
> Example
>     python announcement_pdf_links.py --url "<public IR / announcement page>" --keyword "results" --max-pages 3
> 
> Dependencies: requests, beautifulsoup4 (pandas optional, only for .xlsx output)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填網址

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--keyword` | `-` | - |
| `--next-text` | `-` | text of the next-page link, e.g. Next or 下一頁 |
| `--max-pages` | `1` | - |
| `--out` | `announcements.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 39 行）
- 函式 `def main()`（第 49 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/announcement_pdf_links.py --url <值> --keyword <值>
```

---

## JSON API 回應結構比較

- **檔案路徑**：`store/web/api_json_compare.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：167 行 · 7163 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較預期同實際 JSON 樣本，列出缺少欄位、類型改變同新增欄位，唔需要連線。

> **程式碼內註解（Docstring）**：
> JSON API 回應結構比較 (covers n300_py_082)
> 
> 比較預期同實際 JSON 樣本，列出缺少欄位、類型改變同新增欄位，唔需要連線。
> 
> Input :
>     --expected   預期 JSON 檔（必填）
>     --actual     實際 JSON 檔（必填）
>     --values     同時比較值（唔填就只比較結構同類型）
>     --ignore     忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id
> Output:
>     JSON_Compare.xlsx，列出路徑同差異；陣列會檢查每一個項目
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python api_json_compare.py --expected expected.xlsx --actual actual.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--expected`，必須）
- 預期 JSON 檔

**2. 唔係工作表**（參數 `--actual`，必須）
- 實際 JSON 檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--expected` | `-` | 預期 JSON 檔（必填） |
| `--actual` | `-` | 實際 JSON 檔（必填） |
| `--values` | `-` | 同時比較值（唔填就只比較結構同類型） |
| `--ignore` | `-` | 忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def txt(v)`（第 34 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 43 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 48 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 60 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 100 行）
- 函式 `def main()`（第 150 行）

## 執行方式
```powershell
python store/web/api_json_compare.py --expected <值> --actual <值>
```

---

## 公開 API JSON 數據定期抓取消化

- **檔案路徑**：`store/web/api_json_to_table.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：129 行 · 5075 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
呼叫公開 JSON API 並攤平欄位匯出為結構化 CSV/Excel。

> **程式碼內註解（Docstring）**：
> Call a public JSON API, flatten the records and save as CSV / Excel (covers py_scr_10).
> 
>     python api_json_to_table.py --url "https://<api>/v1/rates" --records "result.records" --out rates.xlsx
>     python api_json_to_table.py --url "https://<api>/items" --param "limit=100" --page-param page --max-pages 20
>     python api_json_to_table.py --url "https://<api>/items" --param "pagesize=100" --offset-param offset --page-size 100
> 
> * --records: dotted path to the list of records inside the JSON
>   (e.g. "data", "result.records"); omitted -> the first list found
> * nested fields are flattened: {"a": {"b": 1}} -> column "a.b";
>   lists of values are joined with "; "
> * paging: --page-param (1, 2, 3 ...) or --offset-param (0, size, 2*size ...);
>   stops when a page returns no records or --max-pages is reached
> * --header "X-Api-Key: ..." for APIs that need a free key you were given
>   (keep keys out of shared scripts - pass them on the command line or set
>   the API_KEY environment variable and use --header-env)
> * --append adds the rows to an existing CSV with a "_fetched_at" column, so
>   a scheduled run builds up a history
> Use only APIs whose terms allow this; respect their rate limits (--pause).
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填 API 網址

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_csv()` 輸出報表或檔案
- `df.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--param` | `-` | name=value query parameter |
| `--header` | `-` | "Name: value" |
| `--header-env` | `-` | "Name:ENV_VAR" - header value read from an environment variable |
| `--records` | `-` | dotted path to the record list |
| `--page-param` | `-` | - |
| `--offset-param` | `-` | - |
| `--page-size` | `100` | - |
| `--max-pages` | `1` | - |
| `--pause` | `1.0` | - |
| `--append` | `-` | - |
| `--out` | `api_data.csv` | - |

## 程式結構
- 函式 `def dig(obj, path)`（第 36 行）
- 函式 `def flatten(records)`（第 54 行）
- 函式 `def main()`（第 62 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/api_json_to_table.py --url <值> --param <值>
```

---

## API UAT 個案批量執行器

- **檔案路徑**：`store/web/api_uat_runner.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：241 行 · 11505 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Excel 讀取測試網址、方法、內容同預期結果，只容許已列明測試網域，輸出通過或失敗。

> **程式碼內註解（Docstring）**：
> API UAT 個案批量執行器 (covers n300_py_083)
> 
> 由 Excel 讀取測試網址、方法、內容同預期結果，只容許已列明測試網域，輸出通過或失敗。
> 
> Input :
>     --cases      個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填）
>     --hosts      容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填）
>     --timeout    每個請求最多等幾多秒（預設 30）
>     --send       真正發送（唔填就只檢查個案表同網域）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     API_UAT_Results.xlsx；Token 請放環境變數 UAT_API_TOKEN，唔會寫入報告
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python api_uat_runner.py --cases cases.xlsx --hosts hosts
> 
> Dependencies: pandas, openpyxl, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Method | 必填 | - |
| URL | 必填 | - |
| Expected Status | 必填 | - |
| Body | 可選 | - |
| Contains | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填） |
| `--hosts` | `-` | 容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填） |
| `--timeout` | `30` | 每個請求最多等幾多秒 |
| `--send` | `-` | 真正發送（唔填就只檢查個案表同網域） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 103 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def to_num(v)`（第 175 行） — 單一值轉數字，轉唔到就係 None。
- 函式 `def run(a)`（第 181 行）
- 函式 `def main()`（第 222 行）

## 執行方式
```powershell
python store/web/api_uat_runner.py --cases <值> --hosts <值>
```

---

## 網站連結死鏈 (404 Broken Link) 檢查

- **檔案路徑**：`store/web/broken_link_checker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：138 行 · 5717 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查網頁所有超連結狀態碼，列出失效網址報表。

> **程式碼內註解（Docstring）**：
> Check every link on a web page (or a small site) and list the broken ones (covers py_scr_09).
> 
>     python broken_link_checker.py --url "https://<your site>/"
>     python broken_link_checker.py --url "https://<your site>/" --depth 1 --same-site-only
> 
> * collects <a href>, plus <img src>, <script src>, <link href> with --assets
> * each link is tested with HEAD (falls back to GET when HEAD is refused)
> * status 400+ or a connection error = broken; 3xx redirects are followed
>   and reported with the final URL
> * --depth 1 also opens the pages on the same site linked from the start
>   page and checks their links (max --max-pages pages)
> * polite: robots.txt honoured for pages it opens, 0.5 s pause, 10 parallel
>   checks at most, generic user agent; mailto:, tel:, javascript: skipped
> Output: link_report.xlsx (or .csv) - Page, Link text, URL, Status, Final URL,
>         Note; broken rows first.
> Best used on your own websites - checking other
> people's sites at scale may breach their terms.
> 
> Dependencies: requests, beautifulsoup4 (pandas optional for .xlsx)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填網址

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `concurrent`, `csv`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--depth` | `0` | - |
| `--max-pages` | `30` | - |
| `--same-site-only` | `-` | check only links on the same site |
| `--assets` | `-` | - |
| `--out` | `link_report.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 36 行）
- 函式 `def links_on(page, html, assets)`（第 49 行）
- 函式 `def check(url, session)`（第 64 行）
- 函式 `def main()`（第 76 行）

## 執行方式
```powershell
python store/web/broken_link_checker.py --url <值> --depth <值>
```

---

## 公開銀行定期存款利率比較表

- **檔案路徑**：`store/web/deposit_rate_compare.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：206 行 · 9043 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
彙整多間銀行公開定存年利率，排序找出最高回報。

> **程式碼內註解（Docstring）**：
> 公開銀行定期存款利率比較表 (covers py2_scr_06)
> 
> No bank is built in. You list the public rate pages you want in a source file;
> the script reads each page's rate table (robots.txt checked, no login) and lines
> the rates up by tenor. Pages that load their rates with JavaScript cannot be read
> this way: type those rates into the source file directly (Rate % column).
> 
> Input : --sources Excel/CSV with columns
>           Bank       name to show
>           URL        public page with an HTML rate table (blank if typed by hand)
>           Match      a word inside the right table, e.g. "HKD" or "港元" (optional)
>           Tenor      for hand-typed rows only, e.g. "3 months"
>           Rate %     for hand-typed rows only
>         --min-amount (optional) is only a note in the output; check each bank's
>         minimum deposit and promotional conditions yourself.
> Output: Excel (--out) with
>           "Rates"   Bank, Tenor (normalised to months), Rate %, Source
>           "Compare" tenor x bank table, best rate per tenor highlighted in "Best"
>           "Raw"     every table row read, for checking
> 
> Example
>     python deposit_rate_compare.py --sources fd_sources.xlsx
>     python deposit_rate_compare.py --sources fd_sources.csv --tenors 1,3,6,12 --out fd_2026_12.xlsx
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--sources`，必須）
- 有 URL 就唔使填 Tenor、Rate %；手填利率就兩樣都要

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Bank | 必填 | - |
| URL | 可選 | - |
| Match | 可選 | - |
| Tenor | 可選 | - |
| Rate % | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--sources` | `-` | - |
| `--tenors` | `1,3,6,12` | months to compare |
| `--pause` | `2.0` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 58 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 69 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 97 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 108 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def tenor_months(text)`（第 119 行）
- 函式 `def rate_of(cells)`（第 141 行）
- 函式 `def read_rates(html, match)`（第 149 行）
- 函式 `def main()`（第 165 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/deposit_rate_compare.py --sources <值> --tenors <值>
```

---

## 每日外幣匯率自動抓取存 Excel

- **檔案路徑**：`store/web/fx_rates_scraper.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：129 行 · 5554 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開匯率網頁並追加紀錄到歷史匯率表。

> **程式碼內註解（Docstring）**：
> Fetch daily FX rates from a public web page and append them to a history file (covers py_scr_01).
> 
> Works with any public page that shows rates in an HTML table (e.g. your
> bank's public "exchange rates" page). You tell the script:
>     --url          the page
>     --match        a word that appears in the table you want (e.g. "USD")
>     --ccy-col      header (or 0-based number) of the currency column
>     --rate-cols    header(s) of the rate column(s) to keep, e.g. "Buy,Sell"
>     --currencies   only keep these, e.g. "USD,EUR,GBP,JPY,CNY"
> Each run appends today's rates (with the fetch time and source URL) to
> fx_history.xlsx (or .csv), skipping a currency already stored for the date
> - so it is safe to run more than once a day or from Task Scheduler.
> 
> Good manners built in: checks robots.txt, identifies itself, one request
> per run, no login. Use only pages whose terms allow automated reading;
> many banks / data vendors forbid it - check first.
> 
> Example
>     python fx_rates_scraper.py --url "https://<public rate page>" --match USD --ccy-col Currency --rate-cols "Buying,Selling" --currencies "USD,EUR,CNY"
> 
> Dependencies: requests, beautifulsoup4, pandas (+ lxml or html5lib for pandas.read_html; falls back to bs4)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填網址

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `hist.to_csv()` 輸出報表或檔案
- `hist.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--match` | `USD` | text that identifies the right table |
| `--ccy-col` | `0` | - |
| `--rate-cols` | `-` | comma separated headers (partial match ok) |
| `--currencies` | `-` | keep only these codes |
| `--history` | `fx_history.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行）
- 函式 `def fetch(url)`（第 51 行）
- 函式 `def tables_from_html(html)`（第 60 行）
- 函式 `def pick_col(df, spec)`（第 76 行）
- 函式 `def main()`（第 85 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/fx_rates_scraper.py --url <值> --match <值>
```

---

## 香港政府公告 / 稅務局新聞監察

- **檔案路徑**：`store/web/gov_notice_monitor.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：162 行 · 7073 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
定期檢查 IRD / GovHK 最新稅務通告並匯出摘要。

> **程式碼內註解（Docstring）**：
> Watch HK Government / IRD announcement pages or RSS feeds for new tax items (covers py_scr_02).
> 
> Give one or more public sources with --source (repeat it) or a sources.txt
> file (one URL per line). Each source may be:
>   * an RSS / Atom feed URL (most GovHK news pages offer one - look for the
>     RSS icon on the site and copy its link), or
>   * a normal HTML "What's New" / press-release list page - every link on
>     the page is treated as an item (filter with --keywords)
> Items are filtered by --keywords (any match in the title; default covers
> profits tax, salaries tax, IRD, MPF, stamp duty, BIR, tax return ...),
> compared with seen_items.json from the previous run, and only NEW items
> are written to:
>     notices_<date>.md   (Markdown digest: title, date, link, source)
>     notices_log.csv     (all new items appended)
> Run it weekly (Task Scheduler) - first run lists everything currently on
> the pages and marks it as seen.
> 
> Polite by design: robots.txt checked, generic user agent, 2 s pause
> between sources, no login, nothing downloaded except the page itself.
> 
> Example
>     python gov_notice_monitor.py --source "<IRD what's new page URL>" --source "<GovHK press release RSS URL>"
>     python gov_notice_monitor.py --sources-file sources.txt --keywords "profits tax,BIR51,provisional tax"
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--sources-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --source

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `state_path.write_text()` 輸出報表或檔案
- `write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `json`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--source` | `-` | - |
| `--sources-file` | `-` | - |
| `--keywords` | `-` | - |
| `--state` | `seen_items.json` | - |
| `--out-dir` | `.` | - |

## 程式結構
- 函式 `def allowed(url)`（第 47 行）
- 函式 `def fetch(url)`（第 57 行）
- 函式 `def parse_feed(text)`（第 64 行）
- 函式 `def parse_html(text, base)`（第 89 行）
- 函式 `def main()`（第 102 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/gov_notice_monitor.py --source <值> --sources-file <值>
```

---

## 公開假期 / 交易日曆自動同步 CSV

- **檔案路徑**：`store/web/hk_holidays_calendar.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：127 行 · 6179 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取香港政府公眾假期 1823 iCal/JSON 轉成標準工作日曆。

> **程式碼內註解（Docstring）**：
> 公開假期 / 交易日曆自動同步 CSV (covers py2_scr_09)
> 
> Reads the Hong Kong general holidays published by the government (1823) as
> open data on data.gov.hk, and builds a working-day calendar.
>   Source (checked 2026-12-19): https://www.1823.gov.hk/common/ical/en.json
>   Chinese names: https://www.1823.gov.hk/common/ical/tc.json  (use --lang tc)
>   The JSON covers the current year, the year before and the year after.
> 
> Input : nothing (downloads the official JSON), or --file a saved copy of it.
>         --year (default: every year in the file); --saturday-working if
>         Saturdays are working days for you; --extra-holidays a CSV of company
>         days off (Date, Name) to add.
> Output: in --out-dir (default "hk_calendar"):
>           hk_holidays_<years>.csv     Date, Weekday, Holiday name
>           hk_workdays_<years>.csv     every date: Weekday, Is Holiday, Is Working Day,
>                                       Working Day No. in month
>           hk_workdays_per_month.csv   working days per month
>         Files are UTF-8 with BOM so Excel shows Chinese correctly.
> 
> Example
>     python hk_holidays_calendar.py --year 2027
>     python hk_holidays_calendar.py --lang tc --saturday-working --extra-holidays company_days.csv
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，可選）
- 留空就自動下載；或者已儲存嘅 JSON

**2. 第一張工作表（名稱任意）**（參數 `--extra-holidays`，可選）
- 只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | - |
| Name | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `days.to_csv()` 輸出報表或檔案
- `h.to_csv()` 輸出報表或檔案
- `per.to_csv()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `json`, `pathlib`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--lang` | `en` | - |
| `--file` | `-` | saved copy of the 1823 JSON |
| `--year` | `-` | - |
| `--saturday-working` | `-` | - |
| `--extra-holidays` | `-` | CSV with Date, Name |
| `--out-dir` | `hk_calendar` | - |

## 程式結構
- 函式 `def allowed(url)`（第 38 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 55 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def holidays_from(data)`（第 70 行）
- 函式 `def main()`（第 82 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/hk_holidays_calendar.py --lang <值> --file <值>
```

---

## 公開網頁 HTML 表格一鍵轉 Excel

- **檔案路徑**：`store/web/html_table_to_excel.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：91 行 · 3310 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
貼上網頁 URL，自動用 `read_html` 提取表格並另存 `.xlsx`。

> **程式碼內註解（Docstring）**：
> Turn every HTML table on a public web page into an Excel sheet (covers py_scr_06).
> 
>     python html_table_to_excel.py --url "https://<public page with tables>"
>     python html_table_to_excel.py --url "<page>" --match "Exchange Rate" --out rates.xlsx
>     python html_table_to_excel.py --file saved_page.html        (a page you saved from the browser)
> 
> --match keeps only tables that contain that text. Numbers like "1,234.50"
> and "(1,234.50)" are converted to real numbers (--keep-text to switch off).
> Sheet "Index" lists each table, its size and the first header cells.
> robots.txt is checked; a page that needs a login cannot be read - save it
> from your browser and use --file instead.
> 
> Dependencies: pandas, lxml, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `t.to_excel()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `io`, `re`, `sys`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--match` | `-` | - |
| `--keep-text` | `-` | - |
| `--out` | `web_tables.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 29 行）
- 函式 `def to_num(s)`（第 39 行）
- 函式 `def main()`（第 52 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/html_table_to_excel.py --url <值> --file <值>
```

---

## 網頁圖片批量下載與自動分類

- **檔案路徑**：`store/web/image_downloader.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：177 行 · 6951 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取公開網頁圖片並按尺寸或格式整理到資料夾。

> **程式碼內註解（Docstring）**：
> 網頁圖片批量下載與自動分類 (covers py2_scr_04)
> 
> Input : --url a public page (robots.txt is checked; no login), or --file a saved page
>         with --base-url for relative links. Options: --min-kb (skip small icons),
>         --types (jpg,png,gif,webp,svg), --max (number of images).
>         Only download images you are allowed to reuse.
> Output: images saved under --out-dir, sorted into sub-folders
>           <format>/<size class>/   size class from pixel width:
>           small (< 400 px), medium (400-1199 px), large (>= 1200 px), unknown
>         plus "images_index.csv": file, source URL, format, width, height, KB.
>         The largest image in a srcset is taken. Duplicate files (same bytes) are skipped.
> 
> Example
>     python image_downloader.py --url "https://<public page>" --out-dir images
>     python image_downloader.py --url "https://<public page>" --types jpg,png --min-kb 30 --max 50
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `p.write_bytes()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `hashlib`, `pathlib`, `re`, `struct`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--base-url` | `-` | - |
| `--out-dir` | `images` | - |
| `--types` | `jpg,jpeg,png,gif,webp,svg` | - |
| `--min-kb` | `5` | - |
| `--max` | `200` | - |
| `--pause` | `1.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 52 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def image_size(b)`（第 64 行） — Return (format, width, height) from the file header; no extra libraries.
- 函式 `def size_class(w)`（第 101 行）
- 函式 `def best_src(img, base)`（第 107 行）
- 函式 `def main()`（第 125 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/image_downloader.py --url <值> --file <值>
```

---

## 招聘網站會計/財務職位薪酬市場抓取

- **檔案路徑**：`store/web/job_salary_scraper.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：210 行 · 10036 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統計職位要求技能、年資同薪金範圍匯出 Excel。

> **程式碼內註解（Docstring）**：
> 招聘網站會計/財務職位薪酬市場抓取 (covers py2_scr_03)
> 
> Collects job ads from a public job-search results page you choose and sums up
> salary ranges, years of experience and skills asked for. No site is built in.
> Many job boards forbid automated reading in their terms or robots.txt: the
> script stops when robots.txt says no, and you should only use it on a site
> whose terms allow it. It never logs in.
> 
> Input : --url        a public search-results page, e.g. accountant jobs in HK
>         --card       CSS selector for one job card on that page (e.g. "article")
>         --title / --company / --salary / --link   CSS selectors inside a card
>         --next       CSS selector of the "next page" link (optional), --pages N
>         --detail     also open each job's own page to read the full text for skills
>         --skills     words to count, default: Excel,SAP,Oracle,Xero,HKFRS,IFRS,
>                      audit,tax,payroll,VBA,Python,Power BI,CPA,HKICPA,ACCA,Cantonese,Mandarin
> Output: Excel (--out) with
>           "Jobs"    title, company, salary text, min / max monthly HKD, years, link
>           "Salary"  count, median min, median max, by job title keyword
>           "Skills"  how many ads mention each skill
>         Salary text like "HK$25,000 - 35,000/month", "$30K-$40K", "HKD 480,000 p.a."
>         is turned into monthly HKD (annual / 12).
> 
> Example
>     python job_salary_scraper.py --url "https://<job site>/search?q=accountant" --card "article" --title "h2" --company ".company" --salary ".salary" --link "a"
>     python job_salary_scraper.py --file saved_results.html --card ".job" --title ".title" --salary ".pay"
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--card` | `-` | - |
| `--title` | `-` | - |
| `--company` | `-` | - |
| `--salary` | `-` | - |
| `--link` | `a` | - |
| `--next` | `-` | - |
| `--pages` | `1` | - |
| `--detail` | `-` | - |
| `--skills` | `-` | - |
| `--pause` | `2.0` | - |
| `--out` | `job_salary.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 43 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 60 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 71 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 99 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 110 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def parse_salary(text)`（第 121 行）
- 函式 `def years(text)`（第 138 行）
- 函式 `def pick(card, sel)`（第 143 行）
- 函式 `def main()`（第 150 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/job_salary_scraper.py --url <值> --file <值>
```

---

## 登入紀錄異常測試報告

- **檔案路徑**：`store/web/login_log_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：244 行 · 11988 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
分析登入匯出檔，核對失敗鎖定、閒置登出同非辦公時間登入是否符合預期。

> **程式碼內註解（Docstring）**：
> 登入紀錄異常測試報告 (covers n300_py_104)
> 
> 分析登入匯出檔，核對失敗鎖定、閒置登出同非辦公時間登入是否符合預期。
> 
> Input :
>     --log        登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）（必填）
>     --max-fails  連續失敗幾多次應該鎖定（預設 5）
>     --idle       閒置幾多分鐘應該自動登出（預設 30）
>     --hours      辦公時間（預設 08:00-20:00）
>     --holidays   公眾假期表，欄位：Date
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Login_Check.xlsx，工作表：Issues、By User
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python login_log_check.py --log log.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--log`，必須）
- 登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Time | 必填 | - |
| Event | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--holidays`，可選）
- 公眾假期表，欄位：Date

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Date | 必填 | 日期 |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 登入紀錄表，欄位：User、Time、Event（Success、Fail、Locked、Unlock、Logout、Timeout、Activity）（必填） |
| `--max-fails` | `5` | 連續失敗幾多次應該鎖定 |
| `--idle` | `30` | 閒置幾多分鐘應該自動登出 |
| `--hours` | `08:00-20:00` | 辦公時間 |
| `--holidays` | `-` | 公眾假期表，欄位：Date |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def day(series)`（第 106 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 119 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 131 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 171 行）
- 函式 `def main()`（第 224 行）

## 執行方式
```powershell
python store/web/login_log_check.py --log <值> --max-fails <值>
```

---

## 競爭對手服務/定價頁面變更通知

- **檔案路徑**：`store/web/page_change_monitor.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：160 行 · 6285 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
對比上次快照，偵測網頁文字或價格改動並輸出差異。

> **程式碼內註解（Docstring）**：
> 競爭對手服務/定價頁面變更通知 (covers py2_scr_05)
> 
> Input : --url (repeat for several pages) or --urls-file, public pages only
>         (robots.txt is checked, no login). --keep-numbers lists price changes.
>         Each run saves the visible text of each page as a snapshot.
> Output: in --dir (default "page_snapshots"):
>           <page>.txt          latest snapshot
>           <page>_<date>.html  side-by-side diff (only when the text changed)
>           changes_log.csv     one line per page per run: changed yes/no, lines
>                               added / removed, prices that appeared or disappeared
>         Exit code 1 when any page changed, so a scheduled task can alert you.
> 
> Example
>     python page_change_monitor.py --url "https://<competitor>/pricing"
>     python page_change_monitor.py --urls-file watch.txt --dir snapshots
> 
> Dependencies: requests (difflib and html.parser are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--urls-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --url

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `rep.write_text()` 輸出報表或檔案
- `snap.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `difflib`, `hashlib`, `html`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--urls-file` | `-` | - |
| `--dir` | `page_snapshots` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 類別 `class TextOnly`（第 67 行）— 方法：`__init__()`, `handle_starttag()`, `handle_endtag()`, `handle_data()`
- 函式 `def allowed(url)`（第 36 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 53 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def visible_text(html)`（第 89 行）
- 函式 `def slug(url)`（第 96 行）
- 函式 `def main()`（第 101 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/page_change_monitor.py --url <值> --urls-file <值>
```

---

## PDF 公開報告目錄與關鍵字快速檢索

- **檔案路徑**：`store/web/pdf_report_search.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：193 行 · 8433 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
下載公開報告後即時搜尋特定詞彙（如「稅務」、「撥備」）出現頁數。

> **程式碼內註解（Docstring）**：
> PDF 公開報告目錄與關鍵字快速檢索 (covers py2_scr_07)
> 
> Input : PDFs on your computer (--pdf, repeat or use a wildcard folder with --folder)
>         and/or public PDF links (--url, repeat; robots.txt checked, no login;
>         downloaded copies are kept in --download-dir).
>         --keywords comma list, e.g. "稅務,撥備,provision,impairment"
>         (plain text, case-insensitive; add --regex to use regular expressions)
> Output: Excel (--out) with
>           "Hits"      keyword, file, page number, text around the hit
>           "Summary"   number of hits per keyword per file, pages listed
>           "Contents"  the PDF bookmarks / outline (table of contents) with page numbers
>         Scanned PDFs (pictures with no text layer) show as "no text" in Summary.
> 
> Example
>     python pdf_report_search.py --pdf annual_report.pdf --keywords "稅務,撥備,going concern"
>     python pdf_report_search.py --url "https://<public report>.pdf" --keywords "impairment,ECL"
>     python pdf_report_search.py --folder reports --keywords "provision" --out hits.xlsx
> 
> Dependencies: requests, pypdf (pandas and openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，同其他來源揀一樣）
- PDF 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- PDF 資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `p.write_bytes()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | - |
| `--folder` | `-` | - |
| `--url` | `-` | - |
| `--keywords` | `-` | - |
| `--regex` | `-` | - |
| `--context` | `60` | characters each side of a hit |
| `--download-dir` | `pdf_downloads` | - |
| `--pause` | `1.5` | - |
| `--out` | `pdf_keyword_hits.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 52 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 63 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 91 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 102 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def outline(reader)`（第 111 行）
- 函式 `def main()`（第 132 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/pdf_report_search.py --pdf <值> --folder <值>
```

---

## 電商 / 供應商商品價格變動追蹤

- **檔案路徑**：`store/web/price_change_tracker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：115 行 · 5355 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較唔同日期抓取嘅價格，列出漲跌幅明細。

> **程式碼內註解（Docstring）**：
> Track product / supplier prices on public web pages and report changes (covers py_scr_05).
> 
> Watch list (watchlist.csv, UTF-8) - one row per item:
>     Item,URL,Selector
>     A4 paper 5 reams,https://<shop>/a4-paper,.product-price
>     Toner HP 26A,https://<supplier>/hp26a,#price
> Selector = CSS selector of the element that shows the price (right-click
> the price in Chrome > Inspect, then Copy > Copy selector). Leave it blank
> to take the first "$123.45"-looking amount on the page.
> Each run:
>   * fetches every URL (robots.txt checked, 3 s pause, no login)
>   * reads the price (HK$ / $ / commas handled)
>   * appends to price_history.csv (date, item, price, url)
>   * prints and saves price_changes_<date>.xlsx: previous price, new price,
>     change, change % - sorted with the biggest moves first
> Use only on sites whose terms allow automated price checks; many shops
> use anti-bot protection, in which case this script will simply fail.
> 
> Example
>     python price_change_tracker.py --watchlist watchlist.csv
> 
> Dependencies: requests, beautifulsoup4, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--watchlist`，必須）
- 只收 CSV

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Item | 必填 | - |
| URL | 必填 | - |
| Selector | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `hist.to_csv()` 輸出報表或檔案
- `rep.to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--watchlist` | `watchlist.csv` | - |
| `--history` | `price_history.csv` | - |
| `--pause` | `3.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 41 行）
- 函式 `def read_price(html, selector)`（第 51 行）
- 函式 `def main()`（第 68 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/price_change_tracker.py --watchlist <值> --history <值>
```

---

## 物業/租金成交價公開資料追蹤

- **檔案路徑**：`store/web/public_table_tracker.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：210 行 · 9504 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
收集公開樓市租務或呎價紀錄成歷史比較表。

> **程式碼內註解（Docstring）**：
> 物業/租金成交價公開資料追蹤 (covers py2_scr_02)
> 
> Keeps a history of a public table of property sale or rent records and
> compares each run with the last one. No website is built in: choose a public
> source whose terms allow automated reading (for example a government open-data
> CSV, or a page that publishes a plain HTML table). The script checks robots.txt
> and never logs in.
> 
> Input : --url  a public page with an HTML table, or a direct .csv / .json link
>         --file the same saved on your computer
>         --match text that appears in the table you want (when the page has several)
>         --key-cols  columns that identify one record (e.g. "Estate,Block,Floor,Flat,Date")
>         --price-col and --area-col (saleable area, sq ft) to add price per sq ft
>         --group-col column to summarise by (e.g. District or Estate)
> Output: history workbook (--history, default property_history.xlsx) with
>           "History"  every record ever seen, with First Seen date
>           "New"      records that are new in this run
>           "Summary"  by group and run date: count, median price, median $/sq ft,
>                      and change vs the previous run
> 
> Example
>     python public_table_tracker.py --url "https://<open data>/transactions.csv" --key-cols "Estate,Flat,Date" --price-col Price --area-col Area --group-col District
>     python public_table_tracker.py --file rent_page.html --match "Monthly Rent" --price-col "Rent" --area-col "Saleable Area" --group-col Estate
> 
> Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅 .html / .csv / .json，或者用 --url；表要有 --key-cols、--price-col 填嘅欄（可加 --area-col、--group-col）

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- `pd.read_json()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--match` | `-` | - |
| `--key-cols` | `-` | - |
| `--price-col` | `-` | - |
| `--area-col` | `-` | - |
| `--group-col` | `-` | - |
| `--history` | `property_history.xlsx` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 函式 `def allowed(url)`（第 42 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 59 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 70 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 98 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 109 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def html_tables(html, match)`（第 118 行）
- 函式 `def load(a)`（第 134 行）
- 函式 `def num(s)`（第 151 行）
- 函式 `def main()`（第 155 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/public_table_tracker.py --url <值> --file <值>
```

---

## RSS 新聞摘要自動收集器

- **檔案路徑**：`store/web/rss_digest.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：150 行 · 5961 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抓取多個財經或科技 RSS 來源，整理成每日 Markdown 簡報。

> **程式碼內註解（Docstring）**：
> Daily Markdown news digest from several RSS / Atom feeds (covers py_scr_08).
> 
> Feeds: --feed URL (repeat) or feeds.txt, one per line; a line may start with
> a label:  "Tax news | https://example.org/rss.xml".
> For every feed the script reads the items published in the last --hours
> (default 24), optionally keeps only items matching --keywords, removes
> duplicates (same link or same title) and writes:
>     digest_<yyyy-mm-dd>.md   grouped by feed: title (link), time, 1-2 line summary
> Paste it into e-mail / Teams / Notion, or open in any Markdown viewer.
> Feeds are fetched politely (robots.txt, 1 s pause, generic user agent).
> 
> Example
>     python rss_digest.py --feeds-file feeds.txt --hours 24 --keywords "tax,IFRS,HKICPA,interest rate"
> 
> Dependencies: requests, lxml

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--feeds-file`，同其他來源揀一樣）
- 文字檔，每行一個 RSS 網址；或者用 --feed

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `email`, `html`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--feed` | `-` | - |
| `--feeds-file` | `-` | - |
| `--hours` | `24` | - |
| `--keywords` | `-` | - |
| `--out-dir` | `.` | - |

## 程式結構
- 函式 `def allowed(url)`（第 35 行）
- 函式 `def parse_date(s)`（第 45 行）
- 函式 `def text_of(el, path)`（第 59 行）
- 函式 `def clean(s, n)`（第 64 行）
- 函式 `def read_feed(url)`（第 70 行）
- 函式 `def main()`（第 87 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/rss_digest.py --feed <值> --feeds-file <值>
```

---

## Sitemap.xml 網站全頁清單匯出

- **檔案路徑**：`store/web/sitemap_export.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：186 行 · 8412 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取網站 sitemap 並匯出全部 URL 與最後更新日期。

> **程式碼內註解（Docstring）**：
> Sitemap.xml 網站全頁清單匯出 (covers py2_scr_08)
> 
> Input : --url  a site home page (sitemaps are found from robots.txt "Sitemap:"
>                lines, else /sitemap.xml) or a sitemap URL directly
>         --file a sitemap .xml (or .xml.gz) saved on your computer
>         Sitemap index files are followed (up to --max-sitemaps). Public only.
> Output: Excel (--out) with
>           "URLs"     URL, Last Modified, Change Freq, Priority, Sitemap
>           "Summary"  URL count per sitemap and per top-level folder,
>                      pages modified in the last 30 / 90 days
> 
> Example
>     python sitemap_export.py --url "https://<your or public site>/"
>     python sitemap_export.py --url "https://<site>/sitemap_index.xml" --out site_pages.xlsx
>     python sitemap_export.py --file sitemap.xml
> 
> Dependencies: requests, lxml, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅 sitemap .xml；或者用 --url

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `gzip`, `pathlib`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--file` | `-` | - |
| `--max-sitemaps` | `50` | - |
| `--pause` | `1.0` | - |
| `--out` | `sitemap_urls.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 33 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 50 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 61 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 89 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 100 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def parse(raw)`（第 109 行）
- 函式 `def main()`（第 126 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/sitemap_export.py --url <值> --file <值>
```

---

## 股票收市價與股息歷史抓取

- **檔案路徑**：`store/web/stock_price_history.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：139 行 · 6313 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量收集指定股票代號嘅歷史價格與派息紀錄。

> **程式碼內註解（Docstring）**：
> Collect closing prices and dividend history for a list of stock codes (covers py_scr_04).
> 
> Data source: any public CSV or JSON download URL that takes the stock code
> in the address. You give the address pattern with {symbol} in it:
>     --price-url "https://<data provider>/download?symbol={symbol}&interval=d"
>     --div-url   "https://<data provider>/dividends?symbol={symbol}"   (optional)
> The script works out the columns itself (Date + Close / Adj Close, and
> Date + Dividend / Amount) from CSV or from a JSON list of records.
> Pick a provider whose terms allow this use (many free sites do not allow
> automated downloads or redistribution) - no provider is hard-coded.
> Codes: --symbols "0005.HK,0700.HK,2800.HK" or --symbols-file codes.txt
> Output: stock_prices.xlsx
>           "Close"      one column per code, one row per date
>           "Dividends"  code, ex-date, amount
>           "Summary"    last close, change vs --since date, dividends in period,
>                        simple dividend yield (dividends in last 12 months / last close)
> 
> Example
>     python stock_price_history.py --symbols "0005.HK,0700.HK" --price-url "https://<provider>/{symbol}.csv" --since 2026-01-01
> 
> Dependencies: requests, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--symbols-file`，同其他來源揀一樣）
- 文字檔，每行一個股票代號；或者用 --symbols

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `io`, `pathlib`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--symbols` | `-` | - |
| `--symbols-file` | `-` | - |
| `--price-url` | `-` | address with {symbol} |
| `--div-url` | `-` | address with {symbol} (optional) |
| `--since` | `-` | - |
| `--pause` | `2.0` | seconds between requests |
| `--out` | `stock_prices.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 39 行）
- 函式 `def load(url)`（第 49 行）
- 函式 `def find_col(df, names)`（第 66 行）
- 函式 `def main()`（第 77 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/stock_price_history.py --symbols <值> --symbols-file <值>
```

---

## 測試環境開工前健康檢查

- **檔案路徑**：`store/web/uat_env_health.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：202 行 · 9846 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按清單檢查 UAT 網址能否連線、狀態碼、回應時間同頁面版本字眼，輸出可以開始或需跟進。

> **程式碼內註解（Docstring）**：
> 測試環境開工前健康檢查 (covers n300_py_043)
> 
> 按清單檢查 UAT 網址能否連線、狀態碼、回應時間同頁面版本字眼，輸出可以開始或需跟進。
> 
> Input :
>     --urls       網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）（必填）
>     --timeout    每個網址最多等幾多秒（預設 15）
>     --slow       幾多秒當作慢（預設 5）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Env_Health.xlsx，只會用 GET 讀取網頁，唔會登入或者提交資料
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_env_health.py --urls urls.xlsx
> 
> Dependencies: pandas, openpyxl, requests

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--urls`，必須）
- 網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Name | 必填 | 姓名、名稱 |
| URL | 必填 | - |
| Expected Status | 可選 | - |
| Contains | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Name=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`, `time`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--urls` | `-` | 網址表，欄位：Name、URL，可加 Expected Status（預設 200）、Contains（頁面要有嘅字）（必填） |
| `--timeout` | `15` | 每個網址最多等幾多秒 |
| `--slow` | `5` | 幾多秒當作慢 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 114 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 154 行）
- 函式 `def main()`（第 184 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/uat_env_health.py --urls <值> --timeout <值>
```

---

## 瀏覽器 HAR 檔慢請求與錯誤分析

- **檔案路徑**：`store/web/uat_har_analyzer.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：127 行 · 6244 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取瀏覽器匯出嘅 HAR 檔，列出錯誤狀態碼、最慢請求同大檔案，並自動遮住登入資料。

> **程式碼內註解（Docstring）**：
> 瀏覽器 HAR 檔慢請求與錯誤分析 (covers n300_py_041)
> 
> 讀取瀏覽器匯出嘅 HAR 檔，列出錯誤狀態碼、最慢請求同大檔案，並自動遮住登入資料。
> 
> Input :
>     --har        瀏覽器匯出嘅 HAR 檔（必填）
>     --slow       幾多秒當作慢（預設 2）
>     --big        幾多 MB 當作大檔案（預設 1）
> Output:
>     UAT_HAR.xlsx，工作表：Summary、Requests；網址參數值會遮住，唔會讀取 Cookie 或內容
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_har_analyzer.py --har har.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--har`，必須）
- 瀏覽器匯出嘅 HAR 檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--har` | `-` | 瀏覽器匯出嘅 HAR 檔（必填） |
| `--slow` | `2` | 幾多秒當作慢 |
| `--big` | `1` | 幾多 MB 當作大檔案 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 111 行）

## 執行方式
```powershell
python store/web/uat_har_analyzer.py --har <值> --slow <值>
```

---

## 應用程式日誌錯誤摘要

- **檔案路徑**：`store/web/uat_log_errors.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：161 行 · 7278 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按時間範圍掃描日誌，將相同錯誤歸類，列出首次出現、次數同相關個案時間。

> **程式碼內註解（Docstring）**：
> 應用程式日誌錯誤摘要 (covers n300_py_042)
> 
> 按時間範圍掃描日誌，將相同錯誤歸類，列出首次出現、次數同相關個案時間。
> 
> Input :
>     --log        日誌檔或者資料夾（.log / .txt）（必填）
>     --from       開始時間，例如 2026-01-31 09:00
>     --to         結束時間
>     --words      搜尋字眼，用 ; 分隔（預設 ERROR;FATAL;Exception;CRITICAL）
> Output:
>     UAT_Log_Errors.xlsx，工作表：Groups（同類錯誤）、Lines；似密碼、Token 同電郵嘅內容會遮住
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_log_errors.py --log log
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--log`，必須）
- 日誌檔或資料夾（.log / .txt）

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--log` | `-` | 日誌檔或者資料夾（.log / .txt）（必填） |
| `--from` | `-` | 開始時間，例如 2026-01-31 09:00 |
| `--to` | `-` | 結束時間 |
| `--words` | `ERROR;FATAL;Exception;CRITICAL` | 搜尋字眼，用 ; 分隔 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def txt(v)`（第 33 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 42 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def files(folder)`（第 47 行）
- 函式 `def out_path(out, src, name)`（第 58 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 70 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 110 行）
- 函式 `def main()`（第 144 行）

## 執行方式
```powershell
python store/web/uat_log_errors.py --log <值> --from <值>
```

---

## 多語言畫面文字匯出檔檢查

- **檔案路徑**：`store/web/ui_translation_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：216 行 · 10513 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較中英文翻譯檔，列出漏譯、變數標記唔一致、過長文字同繁簡混用。

> **程式碼內註解（Docstring）**：
> 多語言畫面文字匯出檔檢查 (covers n300_py_089)
> 
> 比較中英文翻譯檔，列出漏譯、變數標記唔一致、過長文字同繁簡混用。
> 
> Input :
>     --file       翻譯表，要有 Key 同各語言欄（必填）
>     --base       原文欄名（預設 EN）
>     --target     譯文欄名（預設 ZH）
>     --script     譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查（預設 trad）
>     --max-len    譯文最多字數（留空唔檢查）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Translation_Check.xlsx，列出漏譯、變數標記唔同、太長同繁簡混用
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python ui_translation_check.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| EN | 必填 | `--base` |
| ZH | 必填 | `--target` |

**唔同名點算**：欄名唔同：填 --map，例如 Key=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 翻譯表，要有 Key 同各語言欄（必填） |
| `--base` | `EN` | 原文欄名 |
| `--target` | `ZH` | 譯文欄名 |
| `--script` | `trad` | 譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查 |
| `--max-len` | `-` | 譯文最多字數（留空唔檢查） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 196 行）

## 執行方式
```powershell
python store/web/ui_translation_check.py --file <值> --base <值>
```

---

## 多網頁 Batch 狀態碼與載入時間檢測

- **檔案路徑**：`store/web/url_health_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：164 行 · 7643 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
批量檢查常用業務網址是否正常運作及回應秒數。

> **程式碼內註解（Docstring）**：
> 多網頁 Batch 狀態碼與載入時間檢測 (covers py2_scr_10)
> 
> Input : --urls-file a .txt (one URL per line) or Excel/CSV with a "URL" column
>         (optional "Name" column), or --url repeated. Use it for your own business
>         pages and services (company site, online banking login page, e-filing,
>         supplier portals). robots.txt is respected unless you add --own-sites
>         for sites you run yourself. Nothing is submitted and nobody is logged in.
>         --slow seconds above which a page is marked SLOW (default 3).
> Output: Excel (--out) with
>           "Results" Name, URL, Status Code, OK / SLOW / ERROR, seconds, final URL
>                     after redirects, page title, SSL certificate error if any
>           "Summary" count by result
>         Exit code 1 when any page is not OK, so a scheduled task can alert you.
> 
> Example
>     python url_health_check.py --urls-file business_links.xlsx
>     python url_health_check.py --url "https://<your site>/" --url "https://<your site>/contact" --slow 2 --own-sites
> 
> Dependencies: requests, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--urls-file`，同其他來源揀一樣）
- 亦可以用 .txt，每行一個網址

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| URL | 必填 | - |
| Name | 可選 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `concurrent`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--urls-file` | `-` | - |
| `--url` | `-` | - |
| `--slow` | `3.0` | - |
| `--own-sites` | `-` | skip robots.txt for sites you run |
| `--workers` | `4` | - |
| `--out` | `url_health.xlsx` | - |

## 程式結構
- 函式 `def allowed(url)`（第 36 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 53 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 64 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 92 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 103 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def check(name, url, own, slow)`（第 112 行）
- 函式 `def main()`（第 132 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/url_health_check.py --urls-file <值> --url <值>
```

---

## 網頁 PDF / Excel 附件批量下載器

- **檔案路徑**：`store/web/web_attachment_downloader.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：134 行 · 5611 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描指定網頁所有 `.pdf`/`.xlsx` 連結並一次下載整理。

> **程式碼內註解（Docstring）**：
> Download all PDF / Excel / Word attachments linked from a public page (covers py_scr_07).
> 
>     python web_attachment_downloader.py --url "https://<public page>" --out-dir downloads
>     python web_attachment_downloader.py --url "<page>" --types pdf --keyword "2026"
>     python web_attachment_downloader.py --list announcements.xlsx --url-col "PDF URL"   (from announcement_pdf_links.py)
> 
> * file types: --types "pdf,xlsx,xls,csv,docx,doc,zip" (default pdf,xlsx,xls,csv,docx)
> * --keyword keeps links whose text or file name contains it
> * files that already exist (same name and size) are skipped, so re-runs only
>   fetch new files; names are made safe for Windows
> * --max-mb skips anything bigger (default 50 MB); --pause seconds between files
> * a log downloads_log.csv records URL, file, size, status
> Public pages only: robots.txt honoured, no login, generic user agent.
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--list`，同其他來源揀一樣）
- 有網址清單先需要；否則用 --url

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| PDF URL | 必填 | `--url-col` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`, `sys`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--list` | `-` | Excel/CSV with a column of file URLs |
| `--url-col` | `PDF URL` | - |
| `--types` | `pdf,xlsx,xls,csv,docx` | - |
| `--keyword` | `-` | - |
| `--out-dir` | `downloads` | - |
| `--max-mb` | `50` | - |
| `--pause` | `2.0` | - |

## 程式結構
- 函式 `def allowed(url)`（第 34 行）
- 函式 `def safe_name(url, text)`（第 48 行）
- 函式 `def collect_links(page, types, keyword)`（第 53 行）
- 函式 `def main()`（第 69 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`dest.unlink`），請小心使用。
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/web_attachment_downloader.py --url <值> --list <值>
```

---

## 網頁文字轉乾淨 Markdown 存檔

- **檔案路徑**：`store/web/web_to_markdown.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：183 行 · 6885 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
擷取文章主體文字、標題與段落並自動另存 `.md`。

> **程式碼內註解（Docstring）**：
> 網頁文字轉乾淨 Markdown 存檔 (covers py2_scr_01)
> 
> Input : one public page (--url), a list of pages (--urls-file, one URL per line),
>         or a page you saved from the browser (--file page.html).
>         The script checks robots.txt, waits between requests and never logs in.
> Output: one .md file per page in --out-dir (default "markdown"):
>           # page title, then headings, paragraphs, lists, block quotes,
>           simple tables and links, in reading order.
>         The main text is taken from <article> or <main> when the page has one,
>         otherwise from the <body> with menus, headers, footers, scripts and
>         forms removed. The source URL and date are written at the top.
> 
> Example
>     python web_to_markdown.py --url "https://<public article>"
>     python web_to_markdown.py --urls-file links.txt --out-dir notes --pause 2
>     python web_to_markdown.py --file saved_page.html
> 
> Dependencies: requests, beautifulsoup4

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--urls-file`，同其他來源揀一樣）
- 文字檔，每行一個網址；或者用 --url

**2. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- 已儲存嘅網頁 .html

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `p.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `bs4` — 解析 HTML / 網頁資料
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`, `time`, `urllib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--url` | `-` | - |
| `--urls-file` | `-` | - |
| `--file` | `-` | - |
| `--out-dir` | `markdown` | - |
| `--pause` | `1.5` | - |

## 程式結構
- 函式 `def allowed(url)`（第 33 行） — True when the site's robots.txt lets this script read the URL.
- 函式 `def polite_get(url, pause)`（第 50 行） — GET a public page after checking robots.txt; waits `pause` seconds first.
- 函式 `def inline(el)`（第 64 行）
- 函式 `def table_md(tb)`（第 84 行）
- 函式 `def block(el, out)`（第 96 行）
- 函式 `def to_markdown(html, source)`（第 133 行）
- 函式 `def safe_name(t)`（第 146 行）
- 函式 `def main()`（第 150 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/web/web_to_markdown.py --url <值> --urls-file <值>
```

---

## 審計詢證函 (Confirmation) 批量生成

- **檔案路徑**：`store/word/audit_confirmations.py`
- **分類**：📝 Word / 文件
- **規模**：175 行 · 8478 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據 AR/AP/銀行清單自動生成各對象嘅詢證函 Word 檔。

> **程式碼內註解（Docstring）**：
> Batch audit confirmation letters (AR / AP / bank) as Word files (covers py_doc_10).
> 
> Input : Excel/CSV list, one row per confirmation:
>           Type      AR | AP | Bank
>           Party     customer / supplier / bank name
>           Address   (optional, multi-line ok)
>           Attn      (optional) contact person
>           Balance   amount per our books (AR: due from party, AP: due to party)
>           Currency  (optional, default HKD)
>           Ref       (optional) our reference / account number shown on the letter
>         Plus --company, --auditor, --auditor-address and --as-at.
> Templates: built-in standard wording per type (edit TEXT below), or your own
>            .docx with {{Party}}, {{Balance}}, {{AsAt}}, {{Auditor}} ...
>            placeholders via --template (one template for all types or
>            --template-ar / --template-ap / --template-bank).
> Output: <out-dir>/<Type>_<NN>_<Party>.docx and a control list
>         Confirmation_Control.xlsx (sent date / received / agreed columns
>         left blank for you). Letters are NOT e-mailed; signatures stay
>         blank for the authorised signatory.
> 
> Example
>     python audit_confirmations.py --input confirm_list.xlsx --company "ABC Limited"         --auditor "XYZ CPA Limited" --auditor-address "Room 1, Central, Hong Kong" --as-at 2026-12-31
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--input`，必須）
- Type＝AR / AP / Bank

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Type | 必填 | - |
| Party | 必填 | - |
| Balance | 必填 | - |
| Address | 可選 | - |
| Attn | 可選 | - |
| Currency | 可選 | - |
| Ref | 可選 | - |

**2. 唔係工作表**（參數 `--template`，可選）
- 自訂 Word 範本，用 {{Party}}、{{Balance}} 等變數；留空就用內置格式

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--company` | `-` | - |
| `--auditor` | `-` | - |
| `--auditor-address` | `-` | - |
| `--as-at` | `-` | yyyy-mm-dd |
| `--template` | `-` | - |
| `--template-ar` | `-` | - |
| `--template-ap` | `-` | - |
| `--template-bank` | `-` | - |
| `--out-dir` | `confirmations` | - |

## 程式結構
- 函式 `def replace_in_paragraph(p, mapping)`（第 56 行）
- 函式 `def iter_paragraphs(container)`（第 86 行）
- 函式 `def builtin_letter(v, company)`（第 95 行）
- 函式 `def main()`（第 120 行）

## 執行方式
```powershell
python store/word/audit_confirmations.py --input <值> --company <值>
```

---

## 雙語 (中/英) 合約段落並排對照表

- **檔案路徑**：`store/word/bilingual_side_by_side.py`
- **分類**：📝 Word / 文件
- **規模**：143 行 · 5564 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取兩份語言版本 Word，自動排成左右對照兩欄表格。

> **程式碼內註解（Docstring）**：
> 雙語 中/英 合約段落並排對照表 (covers py2_doc_04)
> 
> Input : --left  English version .docx, --right Chinese version .docx
>         Paragraphs are paired in order. Two ways to pair:
>           --by order    (default) the n-th paragraph with the n-th paragraph
>           --by number   pair by clause numbers at the start of a paragraph
>                         ("1.", "1.2", "(a)", "第一條", "第1條", "Clause 3"),
>                         with unnumbered paragraphs kept in order after them
>         Empty paragraphs are skipped; table text is included row by row.
> Output: .docx (--out) in landscape with a 2-column table (left | right),
>         header row repeated on each page, and a third narrow column "Check"
>         marked "?" where one side is missing or the clause numbers differ.
>         A summary line shows how many paragraphs each side had.
> 
> Example
>     python bilingual_side_by_side.py --left agreement_en.docx --right agreement_tc.docx
>     python bilingual_side_by_side.py --left en.docx --right tc.docx --by number --out compare.docx
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--left`，必須）
- 英文版 .docx

**2. 唔係工作表**（參數 `--right`，必須）
- 中文版 .docx

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--left` | `-` | - |
| `--right` | `-` | - |
| `--by` | `order` | - |
| `--left-title` | `English` | - |
| `--right-title` | `中文` | - |
| `--out` | `side_by_side.docx` | - |

## 程式結構
- 函式 `def cn_to_int(s)`（第 34 行）
- 函式 `def clause_no(text)`（第 47 行）
- 函式 `def paragraphs(path)`（第 61 行）
- 函式 `def pair(left, right, by)`（第 78 行）
- 函式 `def main()`（第 100 行）

## 執行方式
```powershell
python store/word/bilingual_side_by_side.py --left <值> --right <值>
```

---

## 合約到期與續約通知日曆檔

- **檔案路徑**：`store/word/contract_calendar.py`
- **分類**：📝 Word / 文件
- **規模**：247 行 · 12483 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由合約表計算通知期限，產生 ICS 日曆檔同九十、六十、三十日跟進清單。

> **程式碼內註解（Docstring）**：
> 合約到期與續約通知日曆檔 (covers n300_py_137)
> 
> 由合約表計算通知期限，產生 ICS 日曆檔同九十、六十、三十日跟進清單。
> 
> Input :
>     --contracts  合約表，欄位：Contract、End Date，可加 Notice Days（通知期日數）、Party、Owner、Auto Renew（必填）
>     --remind     通知期限之前幾多日提醒，用 ; 分隔（預設 90;60;30）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Contracts.ics（可匯入 Outlook / Google 日曆）同 Contracts_Followup.xlsx
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python contract_calendar.py --contracts contracts.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--contracts`，必須）
- 合約表，欄位：Contract、End Date，可加 Notice Days（通知期日數）、Party、Owner、Auto Renew

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Contract | 必填 | - |
| End Date | 必填 | - |
| Notice Days | 可選 | - |
| Party | 可選 | - |
| Owner | 可選 | 負責人、Assignee |
| Auto Renew | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Contract=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `q.write_bytes()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `hashlib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--contracts` | `-` | 合約表，欄位：Contract、End Date，可加 Notice Days（通知期日數）、Party、Owner、Auto Renew（必填） |
| `--remind` | `90;60;30` | 通知期限之前幾多日提醒，用 ; 分隔 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def num(series)`（第 101 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 116 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 129 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 134 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 146 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 186 行）
- 函式 `def main()`（第 229 行）

## 執行方式
```powershell
python store/word/contract_calendar.py --contracts <值> --remind <值>
```

---

## Word 合同關鍵條款/日期/金額抽取

- **檔案路徑**：`store/word/contract_terms_extractor.py`
- **分類**：📝 Word / 文件
- **規模**：108 行 · 5668 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用正則表達式抽取合約金額、續約日、雙方名稱匯總 Excel。

> **程式碼內註解（Docstring）**：
> Pull key terms out of Word contracts into one Excel register (covers py_doc_06).
> 
> For each .docx in a folder the script looks for (regular expressions - a
> starting point, always review the "Context" column):
>   * Parties          "between X ... and Y", "This Agreement is made ... by X"
>                      and Chinese "甲方：X", "乙方：Y"
>   * Contract date    "dated 1 January 2026", "made on ..."
>   * Start / end      "commencing on / from ...", "expire(s) on ...",
>                      "until ...", "for a term of N years/months"
>   * Renewal          sentences with renew / renewal / auto-renew / extension
>                      and notice periods ("N days' notice")
>   * Amounts          HK$ / HKD / US$ / USD / RMB / $ amounts (largest listed first)
>   * Governing law    "governed by the laws of ..."
> Dates are read in day-first order (HK style): 01/02/2026 = 1 Feb 2026.
> Output: Contract_Register.xlsx: one row per file (summary) + "Details"
>         sheet with every hit and the sentence it came from.
> 
> Example
>     python contract_terms_extractor.py --folder contracts
> 
> Dependencies: python-docx, re, pandas

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 合約資料夾 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--out` | `Contract_Register.xlsx` | - |

## 程式結構
- 函式 `def doc_text(path)`（第 48 行）
- 函式 `def amount_value(s)`（第 57 行）
- 函式 `def context(text, start, end, width)`（第 66 行）
- 函式 `def main()`（第 71 行）

## 執行方式
```powershell
python store/word/contract_terms_extractor.py --folder <值> --out <值>
```

---

## 已知問題清單自動產生

- **檔案路徑**：`store/word/defect_known_issues.py`
- **分類**：📝 Word / 文件
- **規模**：165 行 · 7691 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由延後修復缺陷產生 Word 已知問題清單，包括影響、臨時處理方法同計劃修復版本。

> **程式碼內註解（Docstring）**：
> 已知問題清單自動產生 (covers n300_py_059)
> 
> 由延後修復缺陷產生 Word 已知問題清單，包括影響、臨時處理方法同計劃修復版本。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填）
>     --status     要列入嘅狀態（預設 Deferred;延後;Won't-Fix;On-Hold）
>     --release    上線版本名稱
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Known_Issues.docx，按嚴重程度排序，未填嘅影響同臨時方法會標示
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_known_issues.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Status | 必填 | 狀態 |
| Severity | 必填 | 嚴重程度 |
| Impact | 可選 | - |
| Workaround | 可選 | - |
| Target Version | 可選 | - |
| Module | 可選 | 模組、功能模組 |
| Owner | 可選 | 負責人、Assignee |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填） |
| `--status` | `Deferred;延後;Won't-Fix;On-Hold` | 要列入嘅狀態 |
| `--release` | `-` | 上線版本名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 118 行）
- 函式 `def main()`（第 147 行）

## 執行方式
```powershell
python store/word/defect_known_issues.py --defects <值> --status <值>
```

---

## 版本說明與缺陷清單交叉核對

- **檔案路徑**：`store/word/defect_release_note_check.py`
- **分類**：📝 Word / 文件
- **規模**：201 行 · 10166 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Word 版本說明抽取缺陷編號，對照清單搵出漏寫、狀態未修復或者多寫項目。

> **程式碼內註解（Docstring）**：
> 版本說明與缺陷清單交叉核對 (covers n300_py_055)
> 
> 由 Word 版本說明抽取缺陷編號，對照清單搵出漏寫、狀態未修復或者多寫項目。
> 
> Input :
>     --doc        Word 版本說明檔 (.docx)（必填）
>     --defects    缺陷表，欄位：Defect ID、Version、Status，可加 Title（必填）
>     --version    今次交付版本（必填）
>     --pattern    缺陷編號格式（正規表示式）（預設 [A-Z][A-Z0-9]*-\d+）
>     --fixed      視為已修復（預設 Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Release_Note_Check.xlsx，列出漏寫、未修復但已寫入同清單冇嘅編號
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_release_note_check.py --doc doc.xlsx --defects defects.xlsx --version version
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--doc`，必須）
- Word 版本說明檔 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Version、Status，可加 Title

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Version | 必填 | 版本 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--doc` | `-` | Word 版本說明檔 (.docx)（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Version、Status，可加 Title（必填） |
| `--version` | `-` | 今次交付版本（必填） |
| `--pattern` | `[A-Z][A-Z0-9]*-\d+` | 缺陷編號格式（正規表示式） |
| `--fixed` | `Resolved;Fixed;Closed;Ready-for-Retest;待重測;已修復;關閉` | 視為已修復 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 102 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 107 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 119 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 159 行）
- 函式 `def main()`（第 181 行）

## 執行方式
```powershell
python store/word/defect_release_note_check.py --doc <值> --defects <值>
```

---

## Word 註解 (Comments) 抽取出 Excel 追蹤表

- **檔案路徑**：`store/word/docx_comments_extract.py`
- **分類**：📝 Word / 文件
- **規模**：165 行 · 7384 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
直接解析 `.docx` XML 提取所有審閱註解與作者時間。

> **程式碼內註解（Docstring）**：
> Word 註解 Comments 抽取出 Excel 追蹤表 (covers py2_doc_06)
> 
> Reads the .docx XML directly (no Word needed).
> 
> Input : --file one .docx or --folder of .docx files.
> Output: Excel (--out, default "comments_tracker.xlsx") with
>           "Comments" file, comment no., author, initials, date/time, the text the
>                      comment is attached to, comment text, reply-to (for replies),
>                      Done (resolved in Word 2013+), and blank "Response" and
>                      "Status" columns for you to fill in
>           "By author" number of comments and open comments per author
>         Date/time is shown as Word stores it (usually UTC).
> 
> Example
>     python docx_comments_extract.py --file audit_report_v3.docx
>     python docx_comments_extract.py --folder review_round2 --out round2_comments.xlsx
> 
> Dependencies: zipfile (standard library), lxml, pandas (openpyxl to write Excel)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `pathlib`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--out` | `comments_tracker.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 28 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 56 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 67 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def text_of(el)`（第 80 行）
- 函式 `def anchored_text(doc_root)`（第 87 行） — comment id -> document text between commentRangeStart and commentRangeEnd
- 函式 `def extract(path)`（第 103 行）
- 函式 `def main()`（第 135 行）

## 執行方式
```powershell
python store/word/docx_comments_extract.py --file <值> --folder <值>
```

---

## 兩份 Word 文件文字差異比對報告

- **檔案路徑**：`store/word/docx_compare_report.py`
- **分類**：📝 Word / 文件
- **規模**：121 行 · 5432 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸出 HTML/MD 紅綠差異報告，快速睇到改咗邊句條款。

> **程式碼內註解（Docstring）**：
> 兩份 Word 文件文字差異比對報告 (covers py2_doc_07)
> 
> Input : --old v1.docx --new v2.docx. Paragraph and table text are compared
>         paragraph by paragraph, then word by word inside changed paragraphs
>         (character by character for Chinese).
>         --ignore-space treats differences in spaces only as no change.
> Output: --out report.html (default "<new name>_vs_<old name>.html"):
>           red strike-through = deleted, green underline = added,
>           unchanged paragraphs folded to keep the report short
>         and a Markdown summary .md next to it: counts of added, deleted and
>         changed paragraphs, with each changed paragraph in a list.
> 
> Example
>     python docx_compare_report.py --old agreement_v1.docx --new agreement_v2.docx
>     python docx_compare_report.py --old a.docx --new b.docx --out changes.html --ignore-space
> 
> Dependencies: python-docx (difflib is in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--old`，必須）
- 舊版 .docx

**2. 唔係工作表**（參數 `--new`，必須）
- 新版 .docx

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `out.write_text()` 輸出報表或檔案
- `write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `difflib`, `html`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--old` | `-` | - |
| `--new` | `-` | - |
| `--ignore-space` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def paras(path)`（第 30 行）
- 函式 `def tokens(s)`（第 47 行）
- 函式 `def inline_diff(a, b)`（第 51 行）
- 函式 `def main()`（第 65 行）

## 執行方式
```powershell
python store/word/docx_compare_report.py --old <值> --new <值>
```

---

## Word 文件圖片批量抽取另存資料夾

- **檔案路徑**：`store/word/docx_extract_images.py`
- **分類**：📝 Word / 文件
- **規模**：75 行 · 2808 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
無損解包 `.docx` 內所有嵌入式圖片至 `data_out`。

> **程式碼內註解（Docstring）**：
> Word 文件圖片批量抽取另存資料夾 (covers py2_doc_08)
> 
> A .docx is a zip file; its pictures are stored unchanged in word/media, so
> copying them out keeps full quality.
> 
> Input : --file one .docx (or .xlsx / .pptx, which work the same way) or
>         --folder of them.
> Output: pictures copied to --out-dir (default "data_out") / <document name> /
>         named <document name>_01.png, _02.jpg ... in the order Word stores them,
>         plus images_list.csv: document, picture file, size in KB.
>         Identical pictures used more than once are saved once.
> 
> Example
>     python docx_extract_images.py --file site_visit_report.docx
>     python docx_extract_images.py --folder reports --out-dir data_out
> 
> Dependencies: none (zipfile, pathlib are in the standard library)

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word / Excel / PowerPoint 檔

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- 檔案資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `p.write_bytes()` 輸出報表或檔案

## 使用套件
- **第三方套件**：無（純標準庫，免安裝）
- **Python 標準庫**：`argparse`, `csv`, `hashlib`, `pathlib`, `re`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--out-dir` | `data_out` | - |

## 程式結構
- 函式 `def natural(s)`（第 28 行）
- 函式 `def main()`（第 32 行）

## 執行方式
```powershell
python store/word/docx_extract_images.py --file <值> --folder <值>
```

---

## Word 內所有超連結抽出並驗證有效性

- **檔案路徑**：`store/word/docx_link_checker.py`
- **分類**：📝 Word / 文件
- **規模**：154 行 · 7010 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出報告內所有外部連結並檢查有冇 404 死鏈。

> **程式碼內註解（Docstring）**：
> Word 內所有超連結抽出並驗證有效性 (covers py2_doc_03)
> 
> Input : --file report.docx or --folder of .docx files. --no-check only lists
>         the links. Links are checked with a normal GET request (no login, no
>         cookies); mailto: and internal bookmarks are listed but not checked.
> Output: Excel (--out, default "docx_links.xlsx") with
>           "Links"   file, display text, URL, status code, OK / BROKEN / ERROR /
>                     NOT CHECKED, final URL after redirects, seconds
>           "Summary" count by result per file
>         Links inside headers, footers and footnotes are included.
> 
> Example
>     python docx_link_checker.py --file annual_report.docx
>     python docx_link_checker.py --folder reports --out link_check.xlsx
> 
> Dependencies: requests, lxml (installed with python-docx), pandas and openpyxl to write Excel

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `lxml` — 第三方功能套件
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- `requests` — 發送 HTTP 請求 / 串接外部 API
- **Python 標準庫**：`argparse`, `pathlib`, `time`, `zipfile`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | - |
| `--folder` | `-` | - |
| `--no-check` | `-` | - |
| `--out` | `docx_links.xlsx` | - |

## 程式結構
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 28 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 56 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def to_date(series)`（第 67 行） — Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026).
- 函式 `def links_in(path)`（第 80 行）
- 函式 `def check(url, cache)`（第 105 行）
- 函式 `def main()`（第 123 行）

## 自動檢查注意點
- ⚠️ 會連線外部網絡（HTTP 請求）。

## 執行方式
```powershell
python store/word/docx_link_checker.py --file <值> --folder <值>
```

---

## Word 文件批量轉純文字 / Markdown

- **檔案路徑**：`store/word/docx_to_markdown.py`
- **分類**：📝 Word / 文件
- **規模**：124 行 · 4455 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將資料夾內 `.docx` 提取為乾淨 `.md`，方便貼俾 AI 摘要。

> **程式碼內註解（Docstring）**：
> Word 文件批量轉純文字 / Markdown (covers py2_doc_01)
> 
> Input : --folder of .docx files (sub-folders too with --recursive), or --file one .docx.
>         Old .doc files are not supported (save them as .docx first).
> Output: one .md (or .txt with --txt) per document in --out-dir (default "md_out"):
>           headings: Title -> #, Heading 1 -> ##, Heading 2 -> ### ...
>           bold / italic and hyperlinks kept, bulleted and numbered lists -> "-" / "1.",
>           tables -> Markdown tables, in the same order as in the document.
>         Headers, footers, text boxes and tracked-change history are not included.
>         A summary line per file shows paragraphs, tables and characters.
> 
> Example
>     python docx_to_markdown.py --folder contracts
>     python docx_to_markdown.py --file report.docx --out-dir for_ai --txt
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

**2. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `dest.write_text()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--recursive` | `-` | - |
| `--txt` | `-` | plain text instead of Markdown |
| `--out-dir` | `md_out` | - |

## 程式結構
- 函式 `def runs_md(p, plain)`（第 28 行）
- 函式 `def para_md(p, plain, counters)`（第 49 行）
- 函式 `def table_md(t, plain)`（第 69 行）
- 函式 `def convert(path, plain)`（第 80 行）
- 函式 `def main()`（第 96 行）

## 執行方式
```powershell
python store/word/docx_to_markdown.py --folder <值> --file <值>
```

---

## Word 批量加上機密浮水印 / 頁尾免責聲明

- **檔案路徑**：`store/word/docx_watermark_footer.py`
- **分類**：📝 Word / 文件
- **規模**：107 行 · 5359 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
統一為對外審閱文件加上頁首頁尾標籤與版本日期。

> **程式碼內註解（Docstring）**：
> Word 批量加上機密浮水印 / 頁尾免責聲明 (covers py2_doc_05)
> 
> Input : --folder of .docx files (or --file one file). Settings:
>           --watermark   diagonal text behind each page, e.g. "CONFIDENTIAL" or
>                         "DRAFT" ("" for none)
>           --header      text at the top right of every page (e.g. "Strictly Private")
>           --disclaimer  footer text (e.g. "For review only. Not for distribution.")
>           --version     version label; the footer shows "<version> | <date>"
> Output: copies in --out-dir (default "marked") with the same names; originals are
>         never changed. Every section of each document gets the header, footer and
>         watermark. Existing header / footer text is kept: the new lines are added
>         below it. The watermark is a standard Word text watermark (the same kind
>         as Design > Watermark), so it can be removed in Word later.
> 
> Example
>     python docx_watermark_footer.py --folder to_client --watermark "CONFIDENTIAL" --disclaimer "For discussion only." --version v1.2
>     python docx_watermark_footer.py --file report.docx --watermark DRAFT --header "Internal" --out-dir draft_copies
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

**2. 唔係工作表**（參數 `--file`，同其他來源揀一樣）
- Word 檔 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `datetime`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--file` | `-` | - |
| `--watermark` | `CONFIDENTIAL` | - |
| `--header` | `-` | - |
| `--disclaimer` | `-` | - |
| `--version` | `-` | - |
| `--out-dir` | `marked` | - |

## 程式結構
- 函式 `def esc(s)`（第 45 行）
- 函式 `def mark(path, out, a)`（第 49 行）
- 函式 `def main()`（第 78 行）

## 執行方式
```powershell
python store/word/docx_watermark_footer.py --folder <值> --file <值>
```

---

## Go / No-Go 決策資料包

- **檔案路徑**：`store/word/go_nogo_pack.py`
- **分類**：📝 Word / 文件
- **規模**：224 行 · 10781 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整合完成準則、未關閉缺陷、遷移差異同風險，產生 Word 決策摘要，建議由負責人填寫。

> **程式碼內註解（Docstring）**：
> Go / No-Go 決策資料包 (covers n300_py_113)
> 
> 整合完成準則、未關閉缺陷、遷移差異同風險，產生 Word 決策摘要，建議由負責人填寫。
> 
> Input :
>     --criteria   完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround
>     --migration  遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）
>     --risks      風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner
>     --project    項目名稱（預設 項目）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Go_NoGo.docx，列出事實同未符合項；決定同簽署由負責人填寫
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python go_nogo_pack.py --criteria criteria.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--criteria`，必須）
- 完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 準則 | 必填 | - |
| 門檻 | 必填 | - |
| 實際 | 必填 | - |
| 結果 | 必填 | - |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，可選）
- 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |
| Workaround | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--migration`，可選）
- 遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| 資料表 | 必填 | - |
| 結果 | 必填 | - |

**4. 第一張工作表（名稱任意）**（參數 `--risks`，可選）
- 風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Risk | 必填 | - |
| Impact | 必填 | - |
| Likelihood | 必填 | - |
| Mitigation | 可選 | - |
| Owner | 可選 | 負責人、Assignee |

**唔同名點算**：欄名唔同：填 --map，例如 準則=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--criteria` | `-` | 完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround |
| `--migration` | `-` | 遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出） |
| `--risks` | `-` | 風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner |
| `--project` | `項目` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def out_path(out, src, name)`（第 122 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 134 行） — 報告用文字：日期只顯示日子。
- 函式 `def is_closed(v)`（第 139 行）
- 函式 `def severity(v)`（第 143 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def add_table(doc, head, rows)`（第 152 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/word/go_nogo_pack.py --criteria <值> --defects <值>
```

---

## Excel 名單批量套印 Word 信件/通知書

- **檔案路徑**：`store/word/mail_merge_letters.py`
- **分類**：📝 Word / 文件
- **規模**：146 行 · 5792 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按 Excel 每一行自動填入 Word 範本佔位符並另存獨立 `.docx`。

> **程式碼內註解（Docstring）**：
> Excel list -> one Word letter / notice per row (covers py_doc_01).
> 
> Template: a normal .docx where you type placeholders {{Column Name}} using the
>           exact header names of your Excel file, e.g.
>               Dear {{Contact}},
>               Our records show HK${{Balance}} due from {{Company}} at {{As At}}.
>           Placeholders work in paragraphs, tables, headers and footers, and
>           keep the formatting of the text around them (bold, font...).
> Data    : Excel/CSV, row 1 = headers. Numbers are written with 2 decimals
>           and thousands separators (--raw-numbers to switch off); dates as
>           d Month yyyy (--date-format to change).
> Output  : <out-dir>/<NNN>_<value of --name-col>.docx  (+ a merge_log.csv)
>           Rows with "N" in a column called "Send" are skipped.
>           Any placeholder left in a letter (typo in the header) is reported.
> 
> Example
>     python mail_merge_letters.py --template reminder.docx --data customers.xlsx --name-col Company
>     python mail_merge_letters.py --template notice.docx --data staff.csv --date-format "%d/%m/%Y"
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）；可以用 --sheet 指定**（參數 `--data`，必須）
- 每列一封信；欄名要同範本 {{欄名}} 一樣

**2. 唔係工作表**（參數 `--template`，必須）
- Word 範本，用 {{欄名}} 做變數

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | - |
| `--data` | `-` | - |
| `--sheet` | `-` | - |
| `--name-col` | `-` | column used in the file name |
| `--out-dir` | `letters` | - |
| `--date-format` | `%d %B %Y` | - |
| `--raw-numbers` | `-` | - |

## 程式結構
- 函式 `def replace_in_paragraph(p, mapping)`（第 36 行）
- 函式 `def iter_paragraphs(container)`（第 66 行）
- 函式 `def all_paragraphs(doc)`（第 75 行）
- 函式 `def fill(doc, mapping)`（第 83 行）
- 函式 `def fmt(v, date_fmt, raw)`（第 91 行）
- 函式 `def main()`（第 103 行）

## 執行方式
```powershell
python store/word/mail_merge_letters.py --template <值> --data <值>
```

---

## 會議紀錄 Word 自動產生 Action Items 表

- **檔案路徑**：`store/word/meeting_action_items.py`
- **分類**：📝 Word / 文件
- **規模**：134 行 · 5707 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
抽取包含 TODO / 負責人 / 截止日嘅段落成待辦清單。

> **程式碼內註解（Docstring）**：
> Make an action-item list from Word meeting minutes (covers py_doc_07).
> 
> Picks up lines (paragraphs and table rows) that look like actions:
>   * start with or contain: Action, Action item, AI:, TODO, To do, Follow up,
>     Follow-up, 跟進, 待辦, 行動
>   * or table rows under a header that has "Action" / "跟進"
> From each line it tries to read:
>   * Owner  - "Owner: Peter", "Responsible: Peter", "負責人：陳生", "(Peter)",
>              "@Peter", or a table column called Owner / PIC / 負責
>   * Due    - "Due: 15/1/2027", "by 31 Jan 2027", "限期：2027-01-15", or a
>              Due / Deadline / 限期 column (day-first dates)
> Output: Excel (or CSV with --csv) with File, No., Action, Owner, Due, Source;
>         overdue items (due before --today) are marked.
>         --md also prints a Markdown checklist you can paste into Notion /
>         Teams / e-mail.
> 
> Example
>     python meeting_action_items.py --input "Minutes 2026-12-15.docx" --md
>     python meeting_action_items.py --folder minutes_2026 --out actions_2026.xlsx
> 
> Dependencies: python-docx, re (pandas used only to write Excel if installed)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 會議紀錄 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `datetime`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--today` | `-` | - |
| `--out` | `Action_Items.xlsx` | - |
| `--csv` | `-` | - |
| `--md` | `-` | - |

## 程式結構
- 函式 `def parse_date(s)`（第 39 行）
- 函式 `def owner_of(text)`（第 52 行）
- 函式 `def due_of(text)`（第 59 行）
- 函式 `def from_doc(path)`（第 64 行）
- 函式 `def main()`（第 96 行）

## 執行方式
```powershell
python store/word/meeting_action_items.py --input <值> --folder <值>
```

---

## 多份 Word 文件自動合併成一本

- **檔案路徑**：`store/word/merge_word_docs.py`
- **分類**：📝 Word / 文件
- **規模**：81 行 · 3267 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按檔名順序合併多個 `.docx`（保留段落與換頁）。

> **程式碼內註解（Docstring）**：
> Merge several Word files into one document, in file-name order (covers py_doc_04).
> 
> Input : --folder (all .docx, sorted by name - number them 01_, 02_ ... to
>         control the order) or --files a.docx b.docx c.docx
> Output: merged .docx. Each file starts on a new page (--no-page-break to
>         run them on). Paragraphs, tables, pictures, bold/italic, styles that
>         exist in the first document are kept.
> Limits of python-docx (check the result):
>   * headers / footers and page setup come from the FIRST file only
>   * numbering (bullets / numbered lists) may restart or change style
>   * styles that exist only in later files fall back to the first file's
>   * comments, footnotes and charts in later files are not carried over
> For a perfect merge use Word: Insert > Object > Text from File.
> 
> Example
>     python merge_word_docs.py --folder board_pack --out Board_Pack_Dec2026.docx
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾，按檔名次序

**2. 唔係工作表**（參數 `--files`，同其他來源揀一樣）
- 指定 Word 檔

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `copy`, `io`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--files` | `-` | - |
| `--out` | `Merged.docx` | - |
| `--no-page-break` | `-` | - |

## 程式結構
- 函式 `def append_doc(master, sub, page_break)`（第 31 行）
- 函式 `def main()`（第 60 行）

## 執行方式
```powershell
python store/word/merge_word_docs.py --folder <值> --files <值>
```

---

## 自動產生月度工作報告 Word 封面與目錄

- **檔案路徑**：`store/word/monthly_report_cover.py`
- **分類**：📝 Word / 文件
- **規模**：160 行 · 6925 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按月份與部門自動套用標準封面、標題樣式與表格框線。

> **程式碼內註解（Docstring）**：
> 自動產生月度工作報告 Word 封面與目錄 (covers py2_doc_02)
> 
> Input : --company, --title (default "Monthly Management Report"), --month YYYY-MM,
>         --department, --prepared-by, --sections "Overview,Financial Results,..."
>         Optional --data Excel: each sheet becomes a table under the section with
>         the same name (or under "Appendix" when no section matches).
>         Optional --logo image for the cover.
> Output: .docx (--out, default "<department>_<month>_report.docx") with
>           cover page (logo, company, title, department, month in words,
>           prepared by, date, "CONFIDENTIAL"), then a table of contents
>           (press F9 in Word, or right-click > Update Field, to fill page numbers),
>           then each section as Heading 1 with a placeholder paragraph,
>           tables with grid borders, bold header row, numbers right-aligned
>           with thousand separators, page numbers "Page X of Y" in the footer.
> 
> Example
>     python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --prepared-by Hugo
>     python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --sections "Overview,Cash,AR,AP" --data dec_tables.xlsx
> 
> Dependencies: python-docx (pandas and openpyxl only for --data)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--data`，可選）
- 可選；工作表名同章節名一樣就會放入嗰章，否則放附錄

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--company` | `-` | - |
| `--title` | `Monthly Management Report` | - |
| `--month` | `-` | YYYY-MM |
| `--department` | `Finance` | - |
| `--prepared-by` | `-` | - |
| `--sections` | `Executive Summary,Financial Results,Cash Flow,Receivables and Payables,Key Issues,Appendix` | - |
| `--data` | `-` | - |
| `--logo` | `-` | - |
| `--font` | `Arial` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def field(paragraph, instr)`（第 35 行）
- 函式 `def borders(table)`（第 48 行）
- 函式 `def add_df(doc, df)`（第 60 行）
- 函式 `def main()`（第 79 行）

## 執行方式
```powershell
python store/word/monthly_report_cover.py --company <值> --title <值>
```

---

## 財務摘要自動填入 Word 月結報告

- **檔案路徑**：`store/word/monthly_report_filler.py`
- **分類**：📝 Word / 文件
- **規模**：160 行 · 6232 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將 Excel KPI 數字與摘要表自動寫入 Word 管理層報告。

> **程式碼內註解（Docstring）**：
> Fill a Word management report with KPI figures and tables from Excel (covers py_doc_08).
> 
> Excel workbook (--data):
>   * sheet "KPI" with two columns: Name | Value   (e.g. Revenue | 1234567.8)
>     -> each {{Name}} in the Word template is replaced by the value
>        (numbers formatted #,##0 or with --decimals; % for names ending in %)
>   * any other sheet, e.g. "PL_Summary", can be inserted as a Word table by
>     putting a paragraph containing only {{TABLE:PL_Summary}} in the template
> Template (--template): your normal report .docx with the placeholders.
>     {{Period}} and {{Report Date}} are always available.
> Output: filled report .docx (formatting of the template kept), plus a list
>         of placeholders that had no value.
> 
> Example
>     python monthly_report_filler.py --template mgmt_report_tpl.docx --data kpi_dec.xlsx --period "December 2026"
> 
> Dependencies: python-docx, pandas

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. KPI**（參數 `--data`，必須）
- 按欄位次序讀，標題文字唔拘；A 欄名稱要同範本 {{名稱}} 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| A 欄 名稱 | 必填 | - |
| B 欄 數值 | 必填 | - |

**2. （其他工作表，名稱自由）**（參數 `--data`，必須）
- 範本寫 {{TABLE:工作表名}} 就會插入成表格

**3. 唔係工作表**（參數 `--template`，必須）
- Word 範本

**唔同名點算**：按欄位次序讀，標題文字唔拘；工作表名要一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `numbers`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | - |
| `--data` | `-` | - |
| `--period` | `-` | - |
| `--decimals` | `0` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 35 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def replace_in_paragraph(p, mapping)`（第 40 行）
- 函式 `def iter_paragraphs(container)`（第 70 行）
- 函式 `def fmt_value(name, v, decimals)`（第 79 行）
- 函式 `def insert_table_after(paragraph, df, decimals)`（第 90 行）
- 函式 `def main()`（第 112 行）

## 執行方式
```powershell
python store/word/monthly_report_filler.py --template <值> --data <值>
```

---

## UAT 簽收 Word 批量填寫

- **檔案路徑**：`store/word/signoff_word_fill.py`
- **分類**：📝 Word / 文件
- **規模**：214 行 · 9124 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將各部門測試結果、已知問題同範圍填入統一簽收範本，輸出待簽文件。

> **程式碼內註解（Docstring）**：
> UAT 簽收 Word 批量填寫 (covers n300_py_112)
> 
> 將各部門測試結果、已知問題同範圍填入統一簽收範本，輸出待簽文件。
> 
> Input :
>     --data       簽收資料表，每列一份文件，欄名對應範本變數（必填）
>     --template   Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式）
>     --name-col   用邊一欄做檔名（預設 Module）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Signoff 資料夾，每列一份 docx；簽署人同日期會留空俾人簽
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python signoff_word_fill.py --data data.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--data`，必須）
- 每列一份文件；其他欄名要同範本 {{欄名}} 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | `--name-col` |

**2. 唔係工作表**（參數 `--template`，可選）
- Word 範本；留空就用內置格式

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--data` | `-` | 簽收資料表，每列一份文件，欄名對應範本變數（必填） |
| `--template` | `-` | Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式） |
| `--name-col` | `Module` | 用邊一欄做檔名 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 102 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 114 行） — 報告用文字：日期只顯示日子。
- 函式 `def add_table(doc, head, rows)`（第 119 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 132 行）
- 函式 `def main()`（第 196 行）

## 執行方式
```powershell
python store/word/signoff_word_fill.py --data <值> --template <值>
```

---

## 報表 FAQ / SOP 手冊自動由 JSON 生成 Word

- **檔案路徑**：`store/word/sop_from_json.py`
- **分類**：📝 Word / 文件
- **規模**：167 行 · 7371 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
維護結構化步驟清單，一鍵輸出排版統一嘅員工 SOP。

> **程式碼內註解（Docstring）**：
> 報表 FAQ / SOP 手冊自動由 JSON 生成 Word (covers py2_doc_09)
> 
> You keep the procedure as a JSON file; the script lays it out the same way
> every time.
> 
> Input : --json sop.json. Make a starter file with --sample. Structure:
>           {
>             "title": "Month-End Closing SOP", "company": "ABC Limited",
>             "owner": "Finance", "version": "1.0", "effective": "2027-01-01",
>             "purpose": "...", "scope": "...",
>             "sections": [
>               {"heading": "Bank reconciliation",
>                "steps": [
>                  {"step": "Download bank statements", "who": "AP clerk", "when": "WD1",
>                   "detail": "...", "tip": "...", "warning": "...", "check": "..."}
>                ],
>                "faq": [{"q": "...", "a": "..."}]}
>             ],
>             "history": [{"version": "1.0", "date": "2026-12-20", "by": "Hugo", "change": "First issue"}]
>           }
> Output: .docx (--out, default "<title>.docx") with a title block and document
>         control table (owner, version, effective date), purpose and scope,
>         each section as Heading 1 with a steps table (No., step, who, when,
>         details), tips, warnings in a shaded box, a sign-off checklist (☐),
>         FAQ as question and answer, and the version history at the end.
> 
> Example
>     python sop_from_json.py --sample > month_end_sop.json
>     python sop_from_json.py --json month_end_sop.json
>     python sop_from_json.py --json ap_sop.json --out AP_SOP_v2.docx
> 
> Dependencies: python-docx (json is in the standard library)

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--json`，必須）
- SOP JSON 檔；可以用 --sample 產生範本

## 輸入與輸出
**讀取 / 輸入來源**：
- `open()` 讀取檔案
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- **Python 標準庫**：`argparse`, `json`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--json` | `-` | - |
| `--sample` | `-` | print a starter JSON |
| `--out` | `-` | - |

## 程式結構
- 函式 `def shade(cell, color)`（第 61 行）
- 函式 `def kv_table(doc, pairs)`（第 70 行）
- 函式 `def box(doc, label, text, color)`（第 81 行）
- 函式 `def main()`（第 91 行）

## 執行方式
```powershell
python store/word/sop_from_json.py --json <值> --sample <值>
```

---

## 會議紀錄抽取驗收條件清單

- **檔案路徑**：`store/word/uat_acceptance_from_minutes.py`
- **分類**：📝 Word / 文件
- **規模**：138 行 · 6113 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Word 需求會議紀錄搵出包含必須、應該、不可以嘅句子，輸出待確認嘅驗收條件表。

> **程式碼內註解（Docstring）**：
> 會議紀錄抽取驗收條件清單 (covers n300_py_012)
> 
> 由 Word 需求會議紀錄搵出包含必須、應該、不可以嘅句子，輸出待確認嘅驗收條件表。
> 
> Input :
>     --doc        Word 會議紀錄檔 (.docx)（必填）
>     --words      關鍵字，用 ; 分隔（預設 必須;應該;不可以;不可;唔可以;一定要;需要;must;shall;should;cannot）
> Output:
>     UAT_Acceptance.xlsx，每句一列，附位置、類型同待確認欄
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_acceptance_from_minutes.py --doc doc.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--doc`，必須）
- Word 會議紀錄 (.docx)

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--doc` | `-` | Word 會議紀錄檔 (.docx)（必填） |
| `--words` | `必須;應該;不可以;不可;唔可以;一定要;需要;must;shall;should;cannot` | 關鍵字，用 ; 分隔 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 27 行）
- 函式 `def txt(v)`（第 32 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 41 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 46 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 58 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 98 行）
- 函式 `def main()`（第 123 行）

## 執行方式
```powershell
python store/word/uat_acceptance_from_minutes.py --doc <值> --words <值>
```

---

## UAT 每日狀態報告產生器

- **檔案路徑**：`store/word/uat_daily_report.py`
- **分類**：📝 Word / 文件
- **規模**：239 行 · 10821 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由執行表同缺陷表產生一頁 Word 日報，包括完成率、通過率、阻塞事項同明日計劃。

> **程式碼內註解（Docstring）**：
> UAT 每日狀態報告產生器 (covers n300_py_106)
> 
> 由執行表同缺陷表產生一頁 Word 日報，包括完成率、通過率、阻塞事項同明日計劃。
> 
> Input :
>     --cases      執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark（必填）
>     --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created
>     --date       報告日期（留空就係今日）
>     --plan       明日計劃，多項用 ; 分隔
>     --project    項目名稱（預設 UAT）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Daily_日期.docx，一頁式日報
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_daily_report.py --cases cases.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--cases`，必須）
- 執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Result | 必填 | 結果、測試結果 |
| Date | 可選 | 日期 |
| Module | 可選 | 模組、功能模組 |
| Title | 可選 | 標題、名稱、Summary |
| Remark | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--defects`，可選）
- 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Severity | 必填 | 嚴重程度 |
| Status | 必填 | 狀態 |
| Title | 可選 | 標題、名稱、Summary |
| Owner | 可選 | 負責人、Assignee |
| Created | 可選 | 開單日期、Created Date |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--cases` | `-` | 執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark（必填） |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created |
| `--date` | `-` | 報告日期（留空就係今日） |
| `--plan` | `-` | 明日計劃，多項用 ; 分隔 |
| `--project` | `UAT` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 104 行）
- 函式 `def day(series)`（第 108 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 121 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 126 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 138 行） — 報告用文字：日期只顯示日子。
- 函式 `def verdict(v)`（第 143 行） — 將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。
- 函式 `def is_closed(v)`（第 155 行）
- 函式 `def severity(v)`（第 159 行） — 嚴重程度統一做 Critical、High、Medium、Low。
- 函式 `def add_table(doc, head, rows)`（第 168 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 181 行）
- 函式 `def main()`（第 219 行）

## 執行方式
```powershell
python store/word/uat_daily_report.py --cases <值> --defects <值>
```

---

## 截圖證據自動編成 Word 報告

- **檔案路徑**：`store/word/uat_evidence_report.py`
- **分類**：📝 Word / 文件
- **規模**：191 行 · 8758 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將每個個案資料夾嘅截圖按步驟排入 Word，加個案編號、測試員、結果同圖片標題。

> **程式碼內註解（Docstring）**：
> 截圖證據自動編成 Word 報告 (covers n300_py_033)
> 
> 將每個個案資料夾嘅截圖按步驟排入 Word，加個案編號、測試員、結果同圖片標題。
> 
> Input :
>     --folder     證據資料夾，每個個案一個子資料夾（必填）
>     --cases      個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected
>     --title      報告標題（預設 UAT-測試證據報告）
>     --width      圖片闊度（厘米）（預設 15）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Evidence.docx，每個個案一節，圖片按檔名次序
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_evidence_report.py --folder folder
> 
> Dependencies: pandas, openpyxl, python-docx, Pillow

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- 證據資料夾，每個個案一個子資料夾，名稱＝Case ID

**2. 第一張工作表（名稱任意）**（參數 `--cases`，可選）
- 個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Case ID | 必填 | 個案編號、測試個案編號、Test Case ID、TC ID、Case No |
| Title | 可選 | 標題、名稱、Summary |
| Tester | 可選 | 測試員、Tested By |
| Result | 可選 | 結果、測試結果 |
| Actual | 可選 | 實際結果、Actual Result |
| Expected | 可選 | 預期結果、Expected Result |

**唔同名點算**：欄名唔同：填 --map，例如 Case ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `PIL` — 第三方功能套件
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `io`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | 證據資料夾，每個個案一個子資料夾（必填） |
| `--cases` | `-` | 個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected |
| `--title` | `UAT-測試證據報告` | 報告標題 |
| `--width` | `15` | 圖片闊度（厘米） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 47 行）
- 函式 `def txt(v)`（第 52 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 61 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 104 行）
- 函式 `def out_path(out, src, name)`（第 115 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 127 行）
- 函式 `def main()`（第 172 行）

## 執行方式
```powershell
python store/word/uat_evidence_report.py --folder <值> --cases <值>
```

---

## UAT 經驗總結報告初稿

- **檔案路徑**：`store/word/uat_lessons_report.py`
- **分類**：📝 Word / 文件
- **規模**：236 行 · 10839 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
整合缺陷原因、延誤同問卷意見，產生做得好、要改善同跟進事項初稿。

> **程式碼內註解（Docstring）**：
> UAT 經驗總結報告初稿 (covers n300_py_119)
> 
> 整合缺陷原因、延誤同問卷意見，產生做得好、要改善同跟進事項初稿。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填）
>     --delays     延誤表，欄位：Task、Planned、Actual，可加 Reason
>     --survey     問卷表，欄位：Module、Score，可加 Comment
>     --project    項目名稱（預設 UAT）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_Lessons.docx，初稿有數據依據，具體做法由團隊補充
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_lessons_report.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Cause | 必填 | - |
| Severity | 可選 | 嚴重程度 |
| Module | 可選 | 模組、功能模組 |
| Created | 可選 | 開單日期、Created Date |
| Closed | 可選 | 關閉日期、Closed Date |

**2. 第一張工作表（名稱任意）**（參數 `--delays`，可選）
- 延誤表，欄位：Task、Planned、Actual，可加 Reason

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Task | 必填 | - |
| Planned | 必填 | - |
| Actual | 必填 | 實際結果、Actual Result |
| Reason | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--survey`，可選）
- 問卷表，欄位：Module、Score，可加 Comment

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Module | 必填 | 模組、功能模組 |
| Score | 必填 | - |
| Comment | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填） |
| `--delays` | `-` | 延誤表，欄位：Task、Planned、Actual，可加 Reason |
| `--survey` | `-` | 問卷表，欄位：Module、Score，可加 Comment |
| `--project` | `UAT` | 項目名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 46 行）
- 函式 `def txt(v)`（第 51 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 60 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 103 行）
- 函式 `def num(series)`（第 107 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 122 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 135 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def show(v)`（第 147 行） — 報告用文字：日期只顯示日子。
- 函式 `def add_table(doc, head, rows)`（第 152 行） — 喺 Word 加有格線同粗體標題嘅表。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 217 行）

## 執行方式
```powershell
python store/word/uat_lessons_report.py --defects <值> --delays <值>
```

---

## 用戶故事轉 Given-When-Then 格式

- **檔案路徑**：`store/word/uat_story_to_gwt.py`
- **分類**：📝 Word / 文件
- **規模**：148 行 · 6843 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將用戶故事表轉成 Given-When-Then 段落，輸出 Word 初稿俾業務用戶審閱。

> **程式碼內註解（Docstring）**：
> 用戶故事轉 Given-When-Then 格式 (covers n300_py_013)
> 
> 將用戶故事表轉成 Given-When-Then 段落，輸出 Word 初稿俾業務用戶審閱。
> 
> Input :
>     --stories    用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_GWT.docx，每個故事有 Given / When / Then 初稿
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_story_to_gwt.py --stories stories.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--stories`，必須）
- 用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Role | 必填 | 角色 |
| Action | 必填 | - |
| Benefit | 可選 | - |
| Criteria | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--stories` | `-` | 用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 40 行）
- 函式 `def txt(v)`（第 45 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 54 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 97 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 109 行）
- 函式 `def main()`（第 132 行）

## 執行方式
```powershell
python store/word/uat_story_to_gwt.py --stories <值> --map <值>
```

---

## Word 批量文字取代 (合約年度/公司名)

- **檔案路徑**：`store/word/word_batch_replace.py`
- **分類**：📝 Word / 文件
- **規模**：153 行 · 5823 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一次將資料夾內所有 `.docx` 指定字詞批量替換並另存。

> **程式碼內註解（Docstring）**：
> Find & replace in every .docx of a folder - contract year, company name ... (covers py_doc_05).
> 
> Pairs come from --pair "old=>new" (repeat the option) or from a 2-column
> Excel/CSV (--pairs-file, columns Find, Replace). Replacements keep the
> formatting of the text (bold, font) and also work when Word has split a
> word into several "runs". Body, tables, headers and footers are searched.
> Originals are NOT changed: results go to --out-dir (default
> <folder>/replaced) with the same file names, plus replace_log.csv with the
> count per file and pair.
> 
> Example
>     python word_batch_replace.py --folder contracts --pair "2025=>2026" --pair "ABC Limited=>ABC Holdings Limited"
>     python word_batch_replace.py --folder letters --pairs-file replace_list.xlsx --whole-word
> 
> Matching is case-sensitive by default (safer for legal names);
> --ignore-case relaxes it. --whole-word stops "2025" matching inside "20251".
> 
> Dependencies: python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 檔資料夾

**2. 第一張工作表（名稱任意）**（參數 `--pairs-file`，同其他來源揀一樣）
- Excel 係按第 1、2 欄讀；唔用檔案可以改用 --pair

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Find | 必填 | - |
| Replace | 必填 | - |

**唔同名點算**：欄名唔同：將標題改成一樣；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
- `open()` 讀取檔案
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- **Python 標準庫**：`argparse`, `csv`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | - |
| `--pair` | `-` | - |
| `--pairs-file` | `-` | - |
| `--ignore-case` | `-` | - |
| `--whole-word` | `-` | - |
| `--out-dir` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 30 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def iter_paragraphs(container)`（第 35 行）
- 函式 `def all_paragraphs(doc)`（第 44 行）
- 函式 `def replace_regex_in_paragraph(p, pattern, new)`（第 54 行） — Replace every match of pattern in p, keeping run formatting. Returns count.
- 函式 `def load_pairs(a)`（第 87 行）
- 函式 `def main()`（第 111 行）

## 執行方式
```powershell
python store/word/word_batch_replace.py --folder <值> --pair <值>
```

---

## Word 文件字數、標題結構與圖片統計

- **檔案路徑**：`store/word/word_doc_stats.py`
- **分類**：📝 Word / 文件
- **規模**：110 行 · 4340 bytes · 更新時間 `2026-12-20 07:58`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查多份報告嘅頁內結構、字數與表格數量並輸出摘要。

> **程式碼內註解（Docstring）**：
> Word report statistics: words, headings, tables, pictures (covers py_doc_09).
> 
> For each .docx (one file or a folder) reports:
>   * English words and Chinese characters (counted separately - Word counts
>     each Chinese character as a word, so "Word count" = both added)
>   * paragraphs, empty paragraphs, headings by level (Heading 1/2/3 or
>     "標題 1"...), tables (+ total rows), pictures, sections, comments
>   * longest paragraph (words) - handy to spot walls of text
>   * an outline of the headings (sheet "Outline")
> Page count is not available without Word itself.
> Output: Doc_Stats.xlsx (or --csv) + a short table on screen.
> 
> Example
>     python word_doc_stats.py --folder "Board pack Dec 2026"
>     python word_doc_stats.py --input report.docx
> 
> Dependencies: python-docx (pandas only for the Excel output)

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `csv`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--out` | `Doc_Stats.xlsx` | - |
| `--csv` | `-` | - |

## 程式結構
- 函式 `def heading_level(p)`（第 31 行）
- 函式 `def stats(path)`（第 41 行）
- 函式 `def main()`（第 77 行）

## 執行方式
```powershell
python store/word/word_doc_stats.py --input <值> --folder <值>
```

---

## Word 文件樣式一致性檢查

- **檔案路徑**：`store/word/word_style_check.py`
- **分類**：📝 Word / 文件
- **規模**：171 行 · 7565 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出文件字型、字號、標題層級同段落樣式偏離範本嘅位置。

> **程式碼內註解（Docstring）**：
> Word 文件樣式一致性檢查 (covers n300_py_135)
> 
> 列出文件字型、字號、標題層級同段落樣式偏離範本嘅位置。
> 
> Input :
>     --file       要檢查嘅 Word 檔 (.docx)（必填）
>     --template   標準範本檔（留空就同文件本身最常用格式比較）
> Output:
>     Style_Check.xlsx，列出字型、字號、標題層級同手動格式偏離嘅位置；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_style_check.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--file`，必須）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--template`，可選）
- 標準 Word 範本

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 要檢查嘅 Word 檔 (.docx)（必填） |
| `--template` | `-` | 標準範本檔（留空就同文件本身最常用格式比較） |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 156 行）

## 執行方式
```powershell
python store/word/word_style_check.py --file <值> --template <值>
```

---

## Word 內所有表格批量提取轉 Excel

- **檔案路徑**：`store/word/word_tables_to_excel.py`
- **分類**：📝 Word / 文件
- **規模**：124 行 · 4951 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
掃描 `.docx` 所有 Table 並逐個工作表匯出成 Excel。

> **程式碼內註解（Docstring）**：
> Extract every table in Word file(s) to Excel, one sheet per table (covers py_doc_03).
> 
> Input : one .docx, or --folder (every .docx in it)
> Output: <name>_tables.xlsx (one per Word file), or with --one-workbook a
>         single workbook for the whole folder. Sheet names: T01, T02 ...
>         (prefixed by the file name in one-workbook mode). An "Index" sheet
>         lists each table with its size and the paragraph text just before it
>         (usually the table caption / heading).
> Cell values that look like numbers - 1,234.50  (1,234.50)  -5  12% - are
> converted to real numbers (--keep-text to switch off). Merged cells are
> repeated in each cell they cover. Nested tables are flattened to text.
> 
> Example
>     python word_tables_to_excel.py --input audit_report.docx
>     python word_tables_to_excel.py --folder contracts --one-workbook --out all_tables.xlsx
> 
> Dependencies: python-docx, pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--input`，同其他來源揀一樣）
- Word 檔 (.docx)

**2. 唔係工作表**（參數 `--folder`，同其他來源揀一樣）
- Word 檔資料夾

## 輸入與輸出
**讀取 / 輸入來源**：
- `load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--input` | `-` | - |
| `--folder` | `-` | - |
| `--one-workbook` | `-` | - |
| `--keep-text` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 37 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def to_value(s, keep_text)`（第 42 行）
- 函式 `def tables_with_captions(doc)`（第 53 行） — Yield (table, text of the paragraph before it) in document order.
- 函式 `def table_to_rows(tbl, keep_text)`（第 65 行）
- 函式 `def main()`（第 73 行）

## 執行方式
```powershell
python store/word/word_tables_to_excel.py --input <值> --folder <值>
```

---

## Word 範本變數檢查器

- **檔案路徑**：`store/word/word_template_vars.py`
- **分類**：📝 Word / 文件
- **規模**：208 行 · 10265 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
搵出 Word 範本所有變數標記，對照 Excel 欄名，列出未填、拼錯同多餘變數。

> **程式碼內註解（Docstring）**：
> Word 範本變數檢查器 (covers n300_py_134)
> 
> 搵出 Word 範本所有變數標記，對照 Excel 欄名，列出未填、拼錯同多餘變數。
> 
> Input :
>     --template   Word 範本檔 (.docx)（必填）
>     --data       資料表，用嚟對照欄名
>     --style      變數標記：{{}}、[]、<<>> 或 «»（預設 {{}}）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Template_Vars.xlsx，工作表：Variables、Unused Columns
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_template_vars.py --template template.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--template`，必須）
- Word 範本 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--data`，可選）
- 資料表；欄名要同範本變數一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `difflib`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--template` | `-` | Word 範本檔 (.docx)（必填） |
| `--data` | `-` | 資料表，用嚟對照欄名 |
| `--style` | `{{}}` | 變數標記：{{}}、[]、<<>> 或 «» |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 101 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 113 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 153 行）
- 函式 `def main()`（第 190 行）

## 執行方式
```powershell
python store/word/word_template_vars.py --template <值> --data <值>
```

---

## Word 詞彙與公司名稱用字檢查

- **檔案路徑**：`store/word/word_terms_check.py`
- **分類**：📝 Word / 文件
- **規模**：224 行 · 11188 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按用字表搵出錯誤簡稱、舊公司名同中英名稱唔一致，輸出段落位置。

> **程式碼內註解（Docstring）**：
> Word 詞彙與公司名稱用字檢查 (covers n300_py_136)
> 
> 按用字表搵出錯誤簡稱、舊公司名同中英名稱唔一致，輸出段落位置。
> 
> Input :
>     --folder     Word 檔資料夾 (.docx)（必填）
>     --terms      用字表，欄位：Wrong、Correct，可加 Note（必填）
>     --pairs      中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）
>     --case       分大小寫
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Terms_Check.xlsx，列出檔案、段落位置同建議用字；原檔冇改動
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python word_terms_check.py --folder folder --terms terms.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--folder`，必須）
- Word 檔資料夾 (.docx)

**2. 第一張工作表（名稱任意）**（參數 `--terms`，必須）
- 用字表，欄位：Wrong、Correct，可加 Note

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Wrong | 必填 | - |
| Correct | 必填 | - |
| Note | 可選 | - |

**3. 第一張工作表（名稱任意）**（參數 `--pairs`，可選）
- 中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| English | 必填 | - |
| Chinese | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Wrong=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--folder` | `-` | Word 檔資料夾 (.docx)（必填） |
| `--terms` | `-` | 用字表，欄位：Wrong、Correct，可加 Note（必填） |
| `--pairs` | `-` | 中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示） |
| `--case` | `-` | 分大小寫 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def files(folder)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 205 行）

## 執行方式
```powershell
python store/word/word_terms_check.py --folder <值> --terms <值>
```

---
