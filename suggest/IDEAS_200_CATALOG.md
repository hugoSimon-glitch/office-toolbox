# PY + VBA 自動化第二批 100 選（Batch 2 目錄）

> Python 本批新增 **50** 項（總計 **108** 項）· VBA 本批新增 **50** 項（總計 **108** 項）
> 全部已匯入網頁控制台 **「💡 建議與 AI Prompt」**！

## Python Batch 2（會計 / 爬蟲 / 資料庫 / Word / Excel 各 10 項）

| ID | 標題 | 難度 | 預計慳時 | 套件 |
| --- | --- | --- | --- | --- |
| `py2_acc_01` | IFRS 16 租賃負債與使用權資產攤銷表 | 高 | 年結 3 小時 | `pandas, openpyxl` |
| `py2_acc_02` | 存貨成本計算器 (FIFO / 加權平均) | 中 | 每月 2 小時 | `pandas, openpyxl` |
| `py2_acc_03` | 應計薪金與年假撥備計算 (Leave Provision) | 中 | 年結 2 小時 | `pandas, openpyxl` |
| `py2_acc_04` | 香港薪俸稅 (Salaries Tax) 標準/累進稅試算 | 低 | 每年 30 分鐘 | `標準庫` |
| `py2_acc_05` | 個人/公司信用卡帳單分類與核對 | 低 | 每月 1 小時 | `pandas, openpyxl` |
| `py2_acc_06` | 壞帳撥備矩陣 (ECL 預期信用損失) | 中 | 年結 2 小時 | `pandas, openpyxl` |
| `py2_acc_07` | 損益表同比 / 環比變動分析 (YoY / MoM) | 低 | 每月 45 分鐘 | `pandas, openpyxl` |
| `py2_acc_08` | 員工佣金 / 花紅階梯式計算器 | 中 | 每月 1 小時 | `pandas, openpyxl` |
| `py2_acc_09` | 三方對數 (PO vs GRN vs Invoice) | 高 | 每週 2 小時 | `pandas, openpyxl` |
| `py2_acc_10` | 損益兩平點 (Break-even) 敏感度分析 | 低 | 每次 30 分鐘 | `pandas, openpyxl` |
| `py2_scr_01` | 網頁文字轉乾淨 Markdown 存檔 | 低 | 每次 10 分鐘 | `requests, beautifulsoup4` |
| `py2_scr_02` | 物業/租金成交價公開資料追蹤 | 中 | 每週 30 分鐘 | `requests, beautifulsoup4, pandas` |
| `py2_scr_03` | 招聘網站會計/財務職位薪酬市場抓取 | 中 | 每月 30 分鐘 | `requests, beautifulsoup4, pandas` |
| `py2_scr_04` | 網頁圖片批量下載與自動分類 | 低 | 每次 15 分鐘 | `requests, beautifulsoup4` |
| `py2_scr_05` | 競爭對手服務/定價頁面變更通知 | 中 | 每週 20 分鐘 | `requests, difflib` |
| `py2_scr_06` | 公開銀行定期存款利率比較表 | 中 | 每週 20 分鐘 | `requests, beautifulsoup4, pandas` |
| `py2_scr_07` | PDF 公開報告目錄與關鍵字快速檢索 | 中 | 每次 30 分鐘 | `requests, pypdf` |
| `py2_scr_08` | Sitemap.xml 網站全頁清單匯出 | 低 | 每次 10 分鐘 | `requests, lxml, pandas` |
| `py2_scr_09` | 公開假期 / 交易日曆自動同步 CSV | 低 | 每年 15 分鐘 | `requests, pandas` |
| `py2_scr_10` | 多網頁 Batch 狀態碼與載入時間檢測 | 低 | 每次 15 分鐘 | `requests, pandas` |
| `py2_db_01` | 兩份 SQLite 資料庫差異比較工具 | 中 | 每次 30 分鐘 | `sqlite3, pandas` |
| `py2_db_02` | SQL 查詢耗時與效能記錄器 | 中 | 每次 20 分鐘 | `sqlite3, time` |
| `py2_db_03` | 自動產生假測試數據填入 SQLite | 低 | 每次 15 分鐘 | `sqlite3, random` |
| `py2_db_04` | SQLite 轉存 JSON / SQL Dump 匯出器 | 低 | 每次 15 分鐘 | `sqlite3, json` |
| `py2_db_05` | 資料表異常數值偵測 (Z-Score / IQR) | 中 | 每月 30 分鐘 | `sqlite3, pandas, numpy` |
| `py2_db_06` | 客戶主檔 (Vendor/Customer Master) 模糊去重 | 中 | 每季 1 小時 | `sqlite3, difflib, pandas` |
| `py2_db_07` | 資料庫歷史快照自動滾動清理 | 低 | 每月 10 分鐘 | `pathlib, datetime` |
| `py2_db_08` | SQLite 全文搜尋 (FTS5) 單據索引庫 | 高 | 每月 1 小時 | `sqlite3, pypdf` |
| `py2_db_09` | SQL 語句批次執行器（讀 `.sql` 檔） | 低 | 每次 15 分鐘 | `sqlite3` |
| `py2_db_10` | Excel 欄位對照規則匯入 DB 自動清洗 | 中 | 每月 45 分鐘 | `sqlite3, pandas, json` |
| `py2_doc_01` | Word 文件批量轉純文字 / Markdown | 低 | 每次 15 分鐘 | `python-docx` |
| `py2_doc_02` | 自動產生月度工作報告 Word 封面與目錄 | 中 | 每月 30 分鐘 | `python-docx` |
| `py2_doc_03` | Word 內所有超連結抽出並驗證有效性 | 低 | 每次 20 分鐘 | `python-docx, requests` |
| `py2_doc_04` | 雙語 (中/英) 合約段落並排對照表 | 中 | 每次 40 分鐘 | `python-docx` |
| `py2_doc_05` | Word 批量加上機密浮水印 / 頁尾免責聲明 | 低 | 每次 15 分鐘 | `python-docx` |
| `py2_doc_06` | Word 註解 (Comments) 抽取出 Excel 追蹤表 | 中 | 每次 30 分鐘 | `zipfile, lxml, pandas` |
| `py2_doc_07` | 兩份 Word 文件文字差異比對報告 | 中 | 每次 25 分鐘 | `python-docx, difflib` |
| `py2_doc_08` | Word 文件圖片批量抽取另存資料夾 | 低 | 每次 10 分鐘 | `zipfile, pathlib` |
| `py2_doc_09` | 報表 FAQ / SOP 手冊自動由 JSON 生成 Word | 中 | 每次 30 分鐘 | `python-docx, json` |
| `py2_doc_10` | Word 薪資單 (Payslip) 批量個人化生成 | 中 | 每月 1 小時 | `python-docx, pandas` |
| `py2_xl_01` | Excel 批量加上/更新自動欄寬與凍結標題 | 低 | 每週 20 分鐘 | `openpyxl` |
| `py2_xl_02` | Excel 跨工作表公式依賴關係清單 | 中 | 每次 30 分鐘 | `openpyxl, re` |
| `py2_xl_03` | 敏感資料匿名化工具 (Data Masking) | 低 | 每週 20 分鐘 | `pandas, openpyxl` |
| `py2_xl_04` | Excel 工作表批量轉獨立 CSV (UTF-8 BOM) | 低 | 每次 15 分鐘 | `pandas, openpyxl` |
| `py2_xl_05` | 動態下拉選單 (Data Validation) 批量加入 | 中 | 每次 25 分鐘 | `openpyxl` |
| `py2_xl_06` | 金額大寫英文 / 繁體中文自動轉換欄 | 低 | 每次 15 分鐘 | `pandas, openpyxl` |
| `py2_xl_07` | Excel 多層表頭 (Multi-header) 攤平工具 | 中 | 每次 30 分鐘 | `pandas, openpyxl` |
| `py2_xl_08` | 隨機抽樣工具 (Audit Sampling Generator) | 低 | 年結 30 分鐘 | `pandas, openpyxl` |
| `py2_xl_09` | Excel 日期時間序列補齊 (填補缺失月份) | 低 | 每次 20 分鐘 | `pandas, openpyxl` |
| `py2_xl_10` | 單一 Excel 檔案瘦身與格式垃圾清理 | 低 | 每次 20 分鐘 | `openpyxl` |

## VBA Batch 2（會計 20 / Excel 20 / Word 10）

| ID | 標題 | 分類 | 難度 | 預計慳時 |
| --- | --- | --- | --- | --- |
| `vba2_acc_01` | IFRS 16 租賃攤銷表自動產生器 | `closing` | 高 | 年結 2 小時 |
| `vba2_acc_02` | 存貨 FIFO 批次扣減核對宏 | `reconciliation` | 高 | 每月 1.5 小時 |
| `vba2_acc_03` | 壞帳撥備 ECL 比率自動套用 | `closing` | 易 | 每季 40 分鐘 |
| `vba2_acc_04` | 香港薪俸稅標準 vs 累進試算 | `closing` | 易 | 每年 30 分鐘 |
| `vba2_acc_05` | 香港利得稅兩級制 (8.25% / 16.5%) 試算 | `closing` | 易 | 每年 30 分鐘 |
| `vba2_acc_06` | 信用卡帳單關鍵字自動分類 | `cleaning` | 易 | 每月 45 分鐘 |
| `vba2_acc_07` | 三方對數 PO / GRN / Invoice 標差異 | `reconciliation` | 高 | 每週 1.5 小時 |
| `vba2_acc_08` | 年假撥備 Leave Provision 自動計算 | `closing` | 易 | 年結 1 小時 |
| `vba2_acc_09` | 員工佣金階梯比例自動計算 | `closing` | 中 | 每月 45 分鐘 |
| `vba2_acc_10` | YoY / MoM 財務比率變動高亮 | `closing` | 易 | 每月 30 分鐘 |
| `vba2_acc_11` | 銀行調節表未兌現支票自動篩選 | `reconciliation` | 中 | 每月 1 小時 |
| `vba2_acc_12` | 支票/收據金額轉英文大寫函式 (UDF) | `export` | 易 | 每週 20 分鐘 |
| `vba2_acc_13` | 多幣別金額自動換算 HKD 總表 | `closing` | 易 | 每月 30 分鐘 |
| `vba2_acc_14` | GL 科目餘額變動方向異常檢查 | `reconciliation` | 中 | 每月 30 分鐘 |
| `vba2_acc_15` | 週末/公眾假期入帳交易抽查標記 | `reconciliation` | 易 | 年結 30 分鐘 |
| `vba2_acc_16` | 整數大額手工傳票篩選器 | `reconciliation` | 易 | 年結 30 分鐘 |
| `vba2_acc_17` | 月度現金收支分類彙總 Dashboard | `closing` | 中 | 每月 45 分鐘 |
| `vba2_acc_18` | 應收帳款逾期提醒等級自動標記 | `reconciliation` | 易 | 每週 25 分鐘 |
| `vba2_acc_19` | 費用報銷超額政策檢查 | `reconciliation` | 易 | 每月 30 分鐘 |
| `vba2_acc_20` | Journal Entry 自動加上標準敘述編號 | `cleaning` | 易 | 每月 20 分鐘 |
| `vba2_xl_01` | 一鍵敏感資料匿名化 (Masking) | `cleaning` | 易 | 每週 20 分鐘 |
| `vba2_xl_02` | 雙欄文字智能合併 (保留日期格式) | `cleaning` | 易 | 每次 15 分鐘 |
| `vba2_xl_03` | 一鍵批量轉成純大寫 / 首字大寫 / 小寫 | `cleaning` | 易 | 每次 10 分鐘 |
| `vba2_xl_04` | 一鍵解除所有工作表篩選並顯示全部列 | `cleaning` | 易 | 每日 10 分鐘 |
| `vba2_xl_05` | 批量隱藏或顯示所有含特定字眼工作表 | `files` | 易 | 每次 15 分鐘 |
| `vba2_xl_06` | 工作表按字母或指定清單重新排序 | `files` | 易 | 每月 15 分鐘 |
| `vba2_xl_07` | 自動將選定範圍儲存格註解匯出成新表 | `cleaning` | 易 | 每次 20 分鐘 |
| `vba2_xl_08` | 一鍵建立標準會計表頭範本 | `closing` | 易 | 每次 10 分鐘 |
| `vba2_xl_09` | 批量檢查重複值並自動填色標示 | `cleaning` | 易 | 每週 20 分鐘 |
| `vba2_xl_10` | 自動產生隨機審計抽樣 (Sample Rows) | `reconciliation` | 易 | 年結 25 分鐘 |
| `vba2_xl_11` | 工作表內所有超連結批量提取為網址欄 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba2_xl_12` | 批量刪除選定範圍內嘅圖片與圖案物件 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba2_xl_13` | 一鍵複製所有工作表名稱到清單 | `files` | 易 | 每次 10 分鐘 |
| `vba2_xl_14` | 自動在每個群組之間插入空白分隔列 | `closing` | 易 | 每次 15 分鐘 |
| `vba2_xl_15` | 將多欄交叉表還原成標準清單 (Unpivot) | `cleaning` | 中 | 每月 45 分鐘 |
| `vba2_xl_16` | 一鍵檢查並高亮空白必填欄位 | `cleaning` | 易 | 每週 20 分鐘 |
| `vba2_xl_17` | 批量將資料夾所有 `.xlsx` 轉存成 PDF | `export` | 中 | 每月 40 分鐘 |
| `vba2_xl_18` | 快速將工作表另存為 UTF-8 CSV | `export` | 易 | 每週 15 分鐘 |
| `vba2_xl_19` | 自動為目前表格產生簡易柱狀圖表 | `closing` | 易 | 每月 20 分鐘 |
| `vba2_xl_20` | 活頁簿所有工作表一鍵設為 A1 視角存檔 | `closing` | 易 | 每月 10 分鐘 |
| `vba2_wd_01` | Word 批量建立標準表格目錄 | `export` | 易 | 每次 20 分鐘 |
| `vba2_wd_02` | Word 文件內所有圖片統一設寬度並置中 | `export` | 易 | 每次 15 分鐘 |
| `vba2_wd_03` | Word 批量轉為純文字 `.txt` 檔案 | `export` | 易 | 每次 15 分鐘 |
| `vba2_wd_04` | Word 自動將指定關鍵字加粗/標黃 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba2_wd_05` | Word 表格內所有數值自動靠右對齊 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba2_wd_06` | Word 多份文件合併成單一主報告 | `export` | 中 | 每次 30 分鐘 |
| `vba2_wd_07` | Word 自動提取所有標題成大綱清單 | `export` | 易 | 每次 15 分鐘 |
| `vba2_wd_08` | Word 保護文件並鎖定只允許填表單 | `export` | 易 | 每次 15 分鐘 |
| `vba2_wd_09` | Word 文件一鍵接受所有追蹤修訂 | `cleaning` | 易 | 每次 10 分鐘 |
| `vba2_wd_10` | Excel 批量產生 Word 標籤/信封地址 | `export` | 易 | 每季 30 分鐘 |