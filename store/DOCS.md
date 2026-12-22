# Office Toolbox — 工具庫自動說明文件（中文版）

> 自動產生時間：`2026-12-20 16:43` · 共掃描 **126** 個 Python 工具 · 語法正常 **126/126** · 檢查提示 **28** 項

## 工具總覽表

| 分類 | 工具名稱 | 檔案 | 行數 | 第三方套件 | 狀態 |
| --- | --- | --- | ---: | --- | --- |
| ⚙️ 自動歸檔 / 提醒 | 檔案自動按月份 / 類型歸檔 | `store/automation/auto_archive_files.py` | 45 | 標準庫 | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 自動檢查 Python 用途並產生中文 MD | `store/automation/auto_doc_generator.py` | 33 | doc_analyzer | ✅ 正常 |
| ⚙️ 自動歸檔 / 提醒 | 稅期 / 月結死線提醒清單產生器 | `store/automation/deadline_reminder.py` | 119 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 大型 CSV 分批轉入 SQLite 防爆記憶體 | `store/database/big_csv_to_sqlite.py` | 80 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | CSV 欄位型態與空值品質稽核 | `store/database/data_quality_audit.py` | 111 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | ERP 匯出檔差異同步 (Upsert) | `store/database/erp_upsert_sync.py` | 145 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 多份 Excel 批量匯入 SQLite 資料庫 | `store/database/excel_to_sqlite.py` | 105 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 自動產生假測試數據填入 SQLite | `store/database/fake_test_data.py` | 133 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | Excel 欄位對照規則匯入 DB 自動清洗 | `store/database/mapping_rules_import.py` | 146 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 客戶主檔 (Vendor/Customer Master) 模糊去重 | `store/database/master_fuzzy_dedupe.py` | 161 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫重複主鍵 / 孤兒紀錄檢查 | `store/database/orphan_check.py` | 96 | pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫結構 (Schema) 自動產生中文 MD | `store/database/schema_to_markdown.py` | 93 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 資料庫歷史快照自動滾動清理 | `store/database/snapshot_rotation.py` | 93 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQL 語句批次執行器（讀 `.sql` 檔） | `store/database/sql_batch_runner.py` | 96 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQL 查詢耗時與效能記錄器 | `store/database/sql_query_timer.py` | 99 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 資料庫自動備份與版本命名 | `store/database/sqlite_backup.py` | 74 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | 兩份 SQLite 資料庫差異比較工具 | `store/database/sqlite_db_compare.py` | 142 | openpyxl, pandas | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 轉存 JSON / SQL Dump 匯出器 | `store/database/sqlite_export_json_sql.py` | 75 | 標準庫 | ✅ 正常 |
| 🗄️ 資料庫 / SQL | SQLite 查詢結果一鍵匯出多表 Excel | `store/database/sqlite_query_to_excel.py` | 123 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 動態下拉選單 (Data Validation) 批量加入 | `store/excel/add_dropdowns.py` | 112 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 金額大寫英文 / 繁體中文自動轉換欄 | `store/excel/amount_in_words.py` | 206 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 銀行存款餘額調節表 (Bank Rec Template) | `store/excel/bank_reconciliation.py` | 169 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 批量清理空格、全形字元與文字數字 | `store/excel/clean_text_numbers.py` | 107 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 兩份 Excel 欄位結構與數值差異比較 | `store/excel/compare_workbooks.py` | 135 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 跨月份歷史交易 SQL 快速對數 | `store/excel/cross_month_recon.py` | 122 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | 敏感資料匿名化工具 (Data Masking) | `store/excel/data_masking.py` | 172 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 批量加上/更新自動欄寬與凍結標題 | `store/excel/excel_autofit_freeze.py` | 136 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 批量合併 Excel / CSV | `store/excel/excel_merger.py` | 49 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel / CSV 雙表對數 (Reconciliation) | `store/excel/excel_reconcile.py` | 86 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | 單一 Excel 檔案瘦身與格式垃圾清理 | `store/excel/excel_slim_cleanup.py` | 122 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 大型檔案轉輕量 Parquet/CSV | `store/excel/excel_to_csv_parquet.py` | 100 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 日期時間序列補齊 (填補缺失月份) | `store/excel/fill_missing_months.py` | 134 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 多層表頭 (Multi-header) 攤平工具 | `store/excel/flatten_multiheader.py` | 145 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 自動套用會計專業排版與條件格式 | `store/excel/format_accounting.py` | 106 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 跨工作表公式依賴關係清單 | `store/excel/formula_dependency_map.py` | 168 | lxml, openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 智能模糊比對 (Fuzzy Match 供應商名) | `store/excel/fuzzy_match_names.py` | 103 | pandas | ✅ 正常 |
| 📊 Excel / 對數 | Intercompany 集團往來對帳表 | `store/excel/ic_recon.py` | 119 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 多工作表一鍵合併成單一總表 | `store/excel/merge_sheets.py` | 104 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 自動產生月度趨勢圖並嵌入 Excel | `store/excel/monthly_trend_chart.py` | 114 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 多維度樞紐匯總 (Pivot Summary Generator) | `store/excel/pivot_summary.py` | 110 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描 | `store/excel/scan_formula_errors.py` | 99 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | Excel 工作表批量轉獨立 CSV (UTF-8 BOM) | `store/excel/sheets_to_csv.py` | 75 | openpyxl | ✅ 正常 |
| 📊 Excel / 對數 | 總表按部門 / 客戶自動分拆成多份獨立 Excel | `store/excel/split_by_column.py` | 100 | openpyxl, pandas | ✅ 正常 |
| 📊 Excel / 對數 | 三方對數 (PO vs GRN vs Invoice) | `store/excel/three_way_match.py` | 134 | openpyxl, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 銀行月結單 PDF 自動提取交易轉 Excel | `store/invoice_pdf/bank_statement_pdf_to_excel.py` | 180 | openpyxl, pandas, pdfplumber | ✅ 正常 |
| 🧾 發票 / PDF | 個人/公司信用卡帳單分類與核對 | `store/invoice_pdf/credit_card_categorise.py` | 107 | openpyxl, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 重複發票 / 重複報銷自動偵測 | `store/invoice_pdf/duplicate_invoices.py` | 128 | openpyxl, pandas | ✅ 正常 |
| 🧾 發票 / PDF | 圖片 / 單據相轉 PDF | `store/invoice_pdf/images_to_pdf.py` | 106 | PIL, pypdf | ✅ 正常 |
| 🧾 發票 / PDF | 發票 / 開支明細彙總報表 | `store/invoice_pdf/invoice_csv_summary.py` | 74 | pandas | ✅ 正常 |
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
| 💰 稅務 / 財務 | 應收帳齡分析（AR 簡易版，自動讀 data_in） | `store/tax_finance/ar_aging_report.py` | 105 | pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 隨機抽樣工具 (Audit Sampling Generator) | `store/tax_finance/audit_sampling.py` | 177 | numpy, openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 損益兩平點 (Break-even) 敏感度分析 | `store/tax_finance/breakeven_sensitivity.py` | 116 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Budget vs Actual 預算差異分析表 | `store/tax_finance/budget_vs_actual.py` | 104 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 員工佣金 / 花紅階梯式計算器 | `store/tax_finance/commission_tiers.py` | 127 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 固定資產折舊計算表 (直線法 / 餘額遞減) | `store/tax_finance/depreciation_calc.py` | 57 | pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 壞帳撥備矩陣 (ECL 預期信用損失) | `store/tax_finance/ecl_provision_matrix.py` | 161 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 員工報銷單據合規檢查 | `store/tax_finance/expense_claim_check.py` | 144 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 常用財務比率快速計算器 | `store/tax_finance/financial_ratios.py` | 43 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 外幣餘額月底匯率重估 (FX Revaluation) | `store/tax_finance/fx_revaluation.py` | 111 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 香港利得稅（兩級制 8.25% / 16.5%）試算表 | `store/tax_finance/hk_profits_tax.py` | 113 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 香港薪俸稅 (Salaries Tax) 標準/累進稅試算 | `store/tax_finance/hk_salaries_tax.py` | 114 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | IFRS 16 租賃負債與使用權資產攤銷表 | `store/tax_finance/ifrs16_lease_schedule.py` | 170 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 存貨成本計算器 (FIFO / 加權平均) | `store/tax_finance/inventory_costing.py` | 156 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Journal Entry (JE) 借貸平衡檢查 | `store/tax_finance/je_balance_check.py` | 103 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 應計薪金與年假撥備計算 (Leave Provision) | `store/tax_finance/leave_provision.py` | 118 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 簡易記帳 SQLite CLI / CSV 雙向同步 | `store/tax_finance/ledger_cli.py` | 180 | 標準庫 | ✅ 正常 |
| 💰 稅務 / 財務 | 香港薪資與強積金 (MPF) 供款自動核對 | `store/tax_finance/mpf_check.py` | 140 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Word 薪資單 (Payslip) 批量個人化生成 | `store/tax_finance/payslip_generator.py` | 157 | docx, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 損益表同比 / 環比變動分析 (YoY / MoM) | `store/tax_finance/pl_yoy_mom.py` | 130 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | 預付費用 (Prepayment) 攤銷時間表 | `store/tax_finance/prepayment_schedule.py` | 131 | openpyxl, pandas | ✅ 正常 |
| 💰 稅務 / 財務 | Trial Balance 一鍵映射至 P&L / BS | `store/tax_finance/tb_to_financials.py` | 142 | openpyxl, pandas | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 上市公司公告 / 財報 PDF 連結收集 | `store/web/announcement_pdf_links.py` | 107 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開 API JSON 數據定期抓取消化 | `store/web/api_json_to_table.py` | 129 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網站連結死鏈 (404 Broken Link) 檢查 | `store/web/broken_link_checker.py` | 138 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開銀行定期存款利率比較表 | `store/web/deposit_rate_compare.py` | 206 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 每日外幣匯率自動抓取存 Excel | `store/web/fx_rates_scraper.py` | 129 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 香港政府公告 / 稅務局新聞監察 | `store/web/gov_notice_monitor.py` | 162 | bs4, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開假期 / 交易日曆自動同步 CSV | `store/web/hk_holidays_calendar.py` | 127 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 公開網頁 HTML 表格一鍵轉 Excel | `store/web/html_table_to_excel.py` | 91 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁圖片批量下載與自動分類 | `store/web/image_downloader.py` | 177 | bs4, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 招聘網站會計/財務職位薪酬市場抓取 | `store/web/job_salary_scraper.py` | 210 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 競爭對手服務/定價頁面變更通知 | `store/web/page_change_monitor.py` | 160 | requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | PDF 公開報告目錄與關鍵字快速檢索 | `store/web/pdf_report_search.py` | 193 | openpyxl, pandas, pypdf, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 電商 / 供應商商品價格變動追蹤 | `store/web/price_change_tracker.py` | 115 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 物業/租金成交價公開資料追蹤 | `store/web/public_table_tracker.py` | 210 | bs4, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | RSS 新聞摘要自動收集器 | `store/web/rss_digest.py` | 150 | lxml, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | Sitemap.xml 網站全頁清單匯出 | `store/web/sitemap_export.py` | 186 | lxml, openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 股票收市價與股息歷史抓取 | `store/web/stock_price_history.py` | 139 | pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 多網頁 Batch 狀態碼與載入時間檢測 | `store/web/url_health_check.py` | 164 | openpyxl, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁 PDF / Excel 附件批量下載器 | `store/web/web_attachment_downloader.py` | 134 | bs4, pandas, requests | ✅ 正常 |
| 🌐 網頁 / 爬蟲 | 網頁文字轉乾淨 Markdown 存檔 | `store/web/web_to_markdown.py` | 183 | bs4, requests | ✅ 正常 |
| 📝 Word / 文件 | 審計詢證函 (Confirmation) 批量生成 | `store/word/audit_confirmations.py` | 175 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 雙語 (中/英) 合約段落並排對照表 | `store/word/bilingual_side_by_side.py` | 143 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 合同關鍵條款/日期/金額抽取 | `store/word/contract_terms_extractor.py` | 108 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 註解 (Comments) 抽取出 Excel 追蹤表 | `store/word/docx_comments_extract.py` | 165 | lxml, openpyxl, pandas | ✅ 正常 |
| 📝 Word / 文件 | 兩份 Word 文件文字差異比對報告 | `store/word/docx_compare_report.py` | 121 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 文件圖片批量抽取另存資料夾 | `store/word/docx_extract_images.py` | 75 | 標準庫 | ✅ 正常 |
| 📝 Word / 文件 | Word 內所有超連結抽出並驗證有效性 | `store/word/docx_link_checker.py` | 154 | lxml, openpyxl, pandas, requests | ✅ 正常 |
| 📝 Word / 文件 | Word 文件批量轉純文字 / Markdown | `store/word/docx_to_markdown.py` | 124 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 批量加上機密浮水印 / 頁尾免責聲明 | `store/word/docx_watermark_footer.py` | 107 | docx | ✅ 正常 |
| 📝 Word / 文件 | Excel 名單批量套印 Word 信件/通知書 | `store/word/mail_merge_letters.py` | 146 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 會議紀錄 Word 自動產生 Action Items 表 | `store/word/meeting_action_items.py` | 134 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 多份 Word 文件自動合併成一本 | `store/word/merge_word_docs.py` | 81 | docx | ✅ 正常 |
| 📝 Word / 文件 | 自動產生月度工作報告 Word 封面與目錄 | `store/word/monthly_report_cover.py` | 160 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 財務摘要自動填入 Word 月結報告 | `store/word/monthly_report_filler.py` | 160 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | 報表 FAQ / SOP 手冊自動由 JSON 生成 Word | `store/word/sop_from_json.py` | 167 | docx | ✅ 正常 |
| 📝 Word / 文件 | Word 批量文字取代 (合約年度/公司名) | `store/word/word_batch_replace.py` | 153 | docx, openpyxl | ✅ 正常 |
| 📝 Word / 文件 | Word 文件字數、標題結構與圖片統計 | `store/word/word_doc_stats.py` | 110 | docx, pandas | ✅ 正常 |
| 📝 Word / 文件 | Word 內所有表格批量提取轉 Excel | `store/word/word_tables_to_excel.py` | 124 | docx, openpyxl, pandas | ✅ 正常 |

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

## 個人/公司信用卡帳單分類與核對

- **檔案路徑**：`store/invoice_pdf/credit_card_categorise.py`
- **分類**：🧾 發票 / PDF
- **規模**：107 行 · 5207 bytes · 更新時間 `2026-12-20 14:16`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
根據商戶關鍵字字典自動將卡數歸類至對應費用科目。

> **程式碼內註解（Docstring）**：
> 個人/公司信用卡帳單分類與核對 (covers py2_acc_05)
> 
> Input : 1. card statement (Excel/CSV) with Date, Description (merchant), Amount
>         2. keyword map (Excel/CSV) with Keyword, Account and optional Note
>            e.g.  UBER -> Travel - local transport;  AWS -> IT - cloud hosting
>         Matching is case-insensitive "contains"; when several keywords match,
>         the longest keyword wins (so "APPLE.COM/BILL" beats "APPLE").
>         Optional --total: the statement total, to check the sum of lines.
> Output: Excel with "Categorised" (each line + Account + matched keyword),
>         "By account" (totals), "Unmatched" (lines needing a new keyword),
>         and "Check" (sum of lines vs --total).
> 
> Example
>     python credit_card_categorise.py --statement card_dec.xlsx --map card_keywords.xlsx
>     python credit_card_categorise.py --statement card.csv --map map.csv --total 28431.50 --out card_dec_coded.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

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
| `--statement` | `-` | - |
| `--map` | `-` | - |
| `--desc-col` | `Description` | - |
| `--amt-col` | `Amount` | - |
| `--total` | `-` | - |
| `--out` | `-` | - |

## 程式結構
- 函式 `def default_out(src, name)`（第 26 行） — Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input.
- 函式 `def save_excel(sheets, out, money_cols, pct_cols)`（第 31 行） — Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
- 函式 `def read_table(path, sheet)`（第 59 行） — Read .xlsx/.xls/.csv into a DataFrame with stripped column names.
- 函式 `def main()`（第 70 行）

## 執行方式
```powershell
python store/invoice_pdf/credit_card_categorise.py --statement <值> --map <值>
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
