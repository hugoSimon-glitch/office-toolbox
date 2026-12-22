"""
PY + VBA 自動命名 / 改名助手（純本地分析，免 API 費）
根據程式碼內容（imports、函式/Sub 名稱、docstring、關鍵字）自動建議
清晰易搵嘅檔名（snake_case .py / mod_*.bas）、中文標題、分類同標籤。
"""
import ast
import re
from pathlib import Path

PY_RULES = [
    (
        ("pdfreader", "pdfwriter", "pypdf", "pdfplumber", "fitz", "pymupdf"),
        {
            "prefix": "pdf",
            "category": "invoice_pdf",
            "tags": ["PDF"],
            "title_prefix": "PDF ",
        },
    ),
    (
        ("reconcil", "recon", "match", "bank_rec", "對數", "對賬", "差異"),
        {
            "prefix": "excel_reconcile",
            "category": "excel",
            "tags": ["對數", "Reconciliation"],
            "title_prefix": "對數 ",
        },
    ),
    (
        ("aging", "帳齡", "賬齡", "overdue", "receivable"),
        {
            "prefix": "ar_aging",
            "category": "tax_finance",
            "tags": ["AR", "帳齡", "Aging"],
            "title_prefix": "帳齡分析 ",
        },
    ),
    (
        ("depreciat", "折舊", "nbv", "salvage", "straight"),
        {
            "prefix": "depreciation",
            "category": "tax_finance",
            "tags": ["折舊", "固定資產"],
            "title_prefix": "折舊計算 ",
        },
    ),
    (
        ("mpf", "payroll", "薪資", "強積金", "tax", "利得稅", "薪俸稅"),
        {
            "prefix": "tax_payroll",
            "category": "tax_finance",
            "tags": ["稅務", "薪資", "MPF"],
            "title_prefix": "稅務/薪資 ",
        },
    ),
    (
        ("ratio", "roe", "roa", "gross_profit", "current_ratio", "財務比率"),
        {
            "prefix": "financial_ratios",
            "category": "tax_finance",
            "tags": ["財務比率", "分析"],
            "title_prefix": "財務比率 ",
        },
    ),
    (
        ("invoice", "vendor", "expense", "發票", "開支", "單據", "供應商"),
        {
            "prefix": "invoice",
            "category": "invoice_pdf",
            "tags": ["發票", "開支"],
            "title_prefix": "發票/單據 ",
        },
    ),
    (
        ("archive", "shutil.move", "shutil.copy", "rename", "歸檔", "整理"),
        {
            "prefix": "auto_archive",
            "category": "automation",
            "tags": ["自動歸檔", "整理"],
            "title_prefix": "檔案自動整理 ",
        },
    ),
    (
        ("outlook", "smtplib", "email", "remind", "電郵", "提醒"),
        {
            "prefix": "email_reminder",
            "category": "automation",
            "tags": ["電郵", "提醒"],
            "title_prefix": "電郵/提醒 ",
        },
    ),
    # --- 通用日常工具（唔止會計） ---
    (
        ("yt_dlp", "youtube", "ffmpeg", "moviepy", "video", "audio", "mp4", "mp3"),
        {
            "prefix": "media_tool",
            "category": "automation",
            "tags": ["影音", "下載"],
            "title_prefix": "影音處理 ",
        },
    ),
    (
        ("deep_translator", "googletrans", "translate", "翻譯"),
        {
            "prefix": "translate_tool",
            "category": "automation",
            "tags": ["翻譯", "文字"],
            "title_prefix": "自動翻譯 ",
        },
    ),
    (
        ("pillow", "pil", "opencv", "cv2", "image", "png", "jpg", "screenshot", "圖片"),
        {
            "prefix": "image_tool",
            "category": "automation",
            "tags": ["圖片", "影像"],
            "title_prefix": "圖片處理 ",
        },
    ),
    (
        ("matplotlib", "seaborn", "plotly", "chart", "圖表"),
        {
            "prefix": "chart_tool",
            "category": "excel",
            "tags": ["圖表", "視覺化"],
            "title_prefix": "圖表產生 ",
        },
    ),
    (
        ("bs4", "beautifulsoup", "selenium", "playwright", "requests.get", "scraper", "爬蟲"),
        {
            "prefix": "web_scraper",
            "category": "web",
            "tags": ["網頁", "爬蟲", "API"],
            "title_prefix": "網頁/資料抓取 ",
        },
    ),
    (
        ("sqlite3", "pymysql", "psycopg", "sqlalchemy", "select ", "資料庫"),
        {
            "prefix": "db_tool",
            "category": "database",
            "tags": ["資料庫", "SQL"],
            "title_prefix": "資料庫工具 ",
        },
    ),
    (
        ("docx", "python-docx", "pptx", "word", "簡報"),
        {
            "prefix": "doc_tool",
            "category": "word",
            "tags": ["Word", "文件"],
            "title_prefix": "Word/文件 ",
        },
    ),
    (
        ("tkinter", "flask", "streamlit", "gradio", "gui"),
        {
            "prefix": "app_tool",
            "category": "automation",
            "tags": ["介面", "小工具"],
            "title_prefix": "應用程式/介面 ",
        },
    ),
    (
        ("zipfile", "tarfile", "backup", "備份", "壓縮"),
        {
            "prefix": "backup_tool",
            "category": "automation",
            "tags": ["備份", "壓縮"],
            "title_prefix": "備份/壓縮 ",
        },
    ),
    (
        ("json", "yaml", "xml", "config"),
        {
            "prefix": "data_format",
            "category": "automation",
            "tags": ["JSON", "資料格式"],
            "title_prefix": "格式/設定處理 ",
        },
    ),
]

ACTION_VERBS = [
    (("split", "拆分", "分拆", "extract_page", "pdfwriter"), "split", "拆分處理"),
    (("merge", "concat", "合併", "combine"), "merge", "批量合併"),
    (("extract", "parse", "提取", "ocr"), "extract", "資料提取"),
    (("summary", "groupby", "彙總", "匯總", "pivot"), "summary", "彙總報表"),
    (("clean", "trim", "strip", "清理", "dedup", "重複", "去重"), "clean", "資料清理"),
    (("reconcil", "diff", "compare", "比對", "核對", "對數"), "reconcile", "核對比較"),
    (("convert", "轉", "to_excel", "export", "匯出"), "convert", "格式轉換"),
    (("check", "validate", "balance", "檢查"), "check", "自動檢查"),
    (("calc", "compute", "計算"), "calc", "計算工具"),
]


def _slugify(text: str, max_len: int = 40) -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_").lower()
    s = re.sub(r"_+", "_", s)
    return s[:max_len].strip("_")


def suggest_python_name(code: str, current_name: str = "") -> dict:
    """根據 Python 程式碼自動建議檔名、中文標題、分類與標籤。"""
    low = (code or "").lower()
    doc_first_line = ""
    func_names = []
    imports = []

    try:
        tree = ast.parse(code or "")
        doc = (ast.get_docstring(tree) or "").strip()
        if doc:
            doc_first_line = doc.splitlines()[0].strip()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for a in node.names:
                    imports.append(a.name.split(".")[0].lower())
            elif isinstance(node, ast.ImportFrom) and node.module:
                imports.append(node.module.split(".")[0].lower())
        for node in tree.body:
            if isinstance(node, ast.FunctionDef) and node.name != "main":
                func_names.append(node.name)
    except SyntaxError:
        pass

    hay = " ".join([low, " ".join(imports), " ".join(func_names).lower(), doc_first_line.lower()])

    prefix = "excel_tool" if any(k in hay for k in ("pandas", "openpyxl", "excel", "csv")) else "py_tool"
    category = "excel"
    tags = []
    title_prefix = ""
    reason_parts = []

    for keywords, rule in PY_RULES:
        if any(k in hay for k in keywords):
            prefix = rule["prefix"]
            category = rule["category"]
            tags.extend(rule["tags"])
            title_prefix = rule["title_prefix"]
            reason_parts.append(f"偵測到 {rule['tags'][0]} 相關套件/關鍵字")
            break

    if "pandas" in imports and "Excel" not in tags:
        tags.append("Excel")
    if "openpyxl" in imports and "openpyxl" not in tags:
        tags.append("openpyxl")

    action_slug = ""
    action_zh = ""
    for keywords, slug, zh in ACTION_VERBS:
        if any(k in hay for k in keywords):
            action_slug = slug
            action_zh = zh
            reason_parts.append(f"動作：{zh}")
            break

    # Build clean filename
    if action_slug and action_slug not in prefix:
        base_name = f"{prefix}_{action_slug}"
    elif func_names and prefix in ("py_tool", "excel_tool"):
        base_name = _slugify(f"{prefix.split('_')[0]}_{func_names[0]}")
    else:
        base_name = prefix

    # Special crisp PDF names
    if prefix == "pdf":
        if "split" in hay or "拆分" in hay:
            base_name = "pdf_split"
            action_zh = "拆分工具"
        elif "merge" in hay or "合併" in hay:
            base_name = "pdf_merge"
            action_zh = "合併工具"
        elif "extract" in hay or "table" in hay or "提取" in hay:
            base_name = "pdf_extract_to_excel"
            action_zh = "資料提取轉 Excel"

    filename = f"{_slugify(base_name)}.py"
    if not filename or filename == ".py":
        filename = "accounting_script.py"

    # Build Chinese title
    if doc_first_line and len(doc_first_line) <= 36:
        title = doc_first_line
    elif title_prefix or action_zh:
        title = f"{title_prefix}{action_zh or '處理工具'}".strip()
    else:
        title = base_name.replace("_", " ").title()

    return {
        "kind": "py",
        "filename": filename,
        "title": title,
        "category": category,
        "tags": list(dict.fromkeys(tags))[:5] or [category],
        "reason": " · ".join(reason_parts) if reason_parts else "根據程式碼結構產生",
    }


# 分類 -> (檔名代碼, 基本標籤, 關鍵字)
VBA_CATEGORY_RULES = {
    "uat": ("UAT", "UAT", (
        "uat", "defect", "defects", "test case", "test cases", "tester", "sign-off", "signoff", "retest", "go-live", "cutover",
        "缺陷", "測試個案", "測試員", "驗收", "簽收", "重測", "上線")),
    "reconciliation": ("Recon", "對賬", (
        "recon", "reconcile", "match", "matching", "unmatched", "compare", "variance", "difference", "aging", "ageing",
        "intercompany", "audit", "sample", "sampling", "flag", "cheque", "outstanding", "unpresented", "abnormal", "dunning",
        "overdue", "policy", "fifo", "invoice", "statements", "je", "holiday", "抽查", "抽樣", "審計", "重複發票", "對數", "對賬", "核對", "比對", "差異", "帳齡", "賬齡")),
    "closing": ("Closing", "月結", (
        "trial balance", "p&l", "balance sheet", "month end", "month-end", "closing", "accrual", "prepayment", "journal",
        "depreciation", "revaluation", "reval", "budget", "dashboard", "chart", "pivot", "print setup", "page setup",
        "report header", "subtotal", "subtotals", "tax", "provision", "commission", "cash flow", "cashflow", "ecl", "hkd",
        "schedule", "yoy", "mom", "variances", "accruals", "protect", "gap", "稅", "撥備", "佣金", "小計", "table of contents", "toc", "月結", "報表", "排版", "折舊", "圖表", "預算")),
    "files": ("Files", "檔案", (
        "merge", "split", "combine", "consolidate", "folder", "workbooks", "rename", "import", "sheet names", "sort sheets",
        "hide sheets", "copy visible", "prefix",
        "合併", "拆分", "分拆", "資料夾", "備份", "匯入")),
    "cleaning": ("Clean", "資料清理", (
        "clean", "trim", "dedup", "duplicates", "remove", "blank", "unmerge", "normalise", "normalize", "convert",
        "text to number", "validation", "dropdown", "upper", "lower", "case", "mask", "shapes", "pictures", "resize", "columns",
        "unpivot", "fill", "fix", "required", "highlight", "keywords", "align", "formula errors", "categorise", "hyperlink", "link", "links", "named range", "清理", "去重", "空白", "清除", "轉換")),
    "export": ("Export", "匯出", (
        "pdf", "outlook", "email", "mail", "export", "screenshot", "png", "letter", "letters", "labels", "confirmation", "draft", "backup", "print", "values", "utf", "words",
        "匯出", "電郵", "截圖", "列印", "信件", "備份")),
}

VBA_TOPIC_TAGS = (
    ("Outlook", r"outlook"), ("PDF", r"exportasfixedformat|\bpdf\b"), ("Word", r"activedocument|word\.application"),
    ("外幣", r"\bfx\b|exchange rate|匯率"), ("樞紐", r"pivot"), ("圖表", r"chartobjects|addchart"),
    ("連結", r"hyperlink|linksources"), ("公式", r"hasformula|formula error|公式"), ("銀行", r"\bbank\b|銀行"),
    ("發票", r"invoice|發票"), ("CSV", r"\.csv"), ("API", r"xmlhttp|winhttp"),
)

VBA_WORDS = {
    "list": "列出", "find": "搜尋", "search": "搜尋", "create": "建立", "make": "建立", "build": "建立", "generate": "產生",
    "export": "匯出", "import": "匯入", "merge": "合併", "combine": "合併", "consolidate": "合併", "split": "拆分",
    "clean": "清理", "clear": "清除", "remove": "移除", "delete": "刪除", "break": "中斷", "update": "更新", "refresh": "重新整理",
    "check": "檢查", "validate": "驗證", "compare": "比較", "match": "配對", "reconcile": "核對", "recon": "核對",
    "highlight": "標示", "format": "格式化", "convert": "轉換", "copy": "複製", "save": "儲存", "send": "發送", "print": "列印",
    "sort": "排序", "filter": "篩選", "count": "計算", "calculate": "計算", "calc": "計算", "sum": "加總",
    "add": "加入", "insert": "插入", "hide": "隱藏", "unhide": "取消隱藏", "protect": "保護", "unprotect": "解除保護",
    "lock": "鎖定", "backup": "備份", "open": "開啟", "extract": "提取", "fill": "填充", "replace": "取代", "show": "顯示",
    "link": "連結", "links": "連結", "hyperlinks": "超連結", "external": "外部", "detail": "明細", "details": "明細",
    "sheet": "工作表", "sheets": "工作表", "worksheet": "工作表", "worksheets": "工作表", "workbook": "活頁簿",
    "workbooks": "活頁簿", "file": "檔案", "files": "檔案", "folder": "資料夾", "row": "列", "rows": "列", "column": "欄",
    "columns": "欄", "cell": "儲存格", "cells": "儲存格", "range": "範圍", "name": "名稱", "names": "名稱",
    "formula": "公式", "formulas": "公式", "error": "錯誤", "errors": "錯誤", "comment": "註解", "comments": "註解",
    "blank": "空白", "empty": "空白", "duplicate": "重複項目", "duplicates": "重複項目", "data": "資料", "text": "文字",
    "number": "數字", "numbers": "數字", "date": "日期", "dates": "日期", "table": "表格", "tables": "表格", "pivot": "樞紐分析",
    "chart": "圖表", "charts": "圖表", "report": "報表", "reports": "報表", "summary": "摘要", "index": "目錄", "toc": "目錄",
    "email": "電郵", "emails": "電郵", "mail": "電郵", "draft": "草稿", "drafts": "草稿", "bank": "銀行", "invoice": "發票",
    "invoices": "發票", "customer": "客戶", "vendor": "供應商", "supplier": "供應商", "account": "科目", "accounts": "科目",
    "journal": "分錄", "entries": "分錄", "balance": "結餘", "budget": "預算", "variance": "差異", "aging": "帳齡",
    "depreciation": "折舊", "accrual": "應計費用", "payment": "付款", "payments": "付款", "month": "月份", "monthly": "每月",
    "batch": "批量", "group": "分組", "groups": "分組", "subtotal": "小計", "subtotals": "小計", "reset": "重設", "setup": "設定",
    "set": "設定", "header": "標題", "headers": "標題", "footer": "頁尾", "flag": "標示", "mark": "標記", "collect": "收集",
    "tax": "稅項", "recalc": "重新計算", "visible": "可見", "statement": "對賬單", "statements": "對賬單", "filters": "篩選",
    "outstanding": "未清", "overdue": "逾期", "cash": "現金", "flow": "流量", "dashboard": "儀表板", "schedule": "時間表",
    "rename": "改名", "resize": "調整大小", "picture": "圖片", "shapes": "圖形", "selection": "選取範圍", "selected": "選取",
    "active": "目前", "align": "對齊", "unmerge": "取消合併", "unpivot": "逆樞紐", "mask": "遮蔽", "audit": "審計",
    "trail": "軌跡", "sample": "樣本", "random": "隨機", "letters": "信件", "labels": "標籤", "value": "數值", "values": "數值",
    "new": "新", "gap": "分隔", "required": "必填", "fields": "欄位", "field": "欄位", "keyword": "關鍵字", "keywords": "關鍵字",
    "document": "文件", "documents": "文件", "docs": "文件", "rates": "匯率", "commission": "佣金", "provision": "撥備",
    "policy": "政策", "expense": "費用", "cheque": "支票", "sequence": "順序", "hyperlink": "超連結", "ledger": "分類帳",
    "reminder": "提醒", "confirmation": "詢證函", "confirmations": "詢證函", "zero": "零值", "unused": "未使用", "url": "網址",
    "urls": "網址", "status": "狀態", "info": "資料", "information": "資料", "word": "Word", "excel": "Excel", "outlook": "Outlook",
    "screenshot": "截圖", "image": "圖片", "images": "圖片", "pictures": "圖片", "all": "所有", "multiple": "多個",
}
VBA_SKIP_WORDS = {"with", "and", "the", "to", "of", "in", "for", "by", "from", "run", "main", "macro", "sub", "my", "a", "do", "on", "as", "into"}
GENERIC_SUBS = {"main", "run", "macro", "macro1", "test", "start", "auto_open"}


def _vba_main_sub(code: str) -> str:
    """主巨集：第一個非 Private 嘅 Sub，其次先係其他 Sub / Function。"""
    subs = re.findall(r"^[ \t]*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function)\s+([A-Za-z_]\w*)", code, re.I | re.M)
    for want in (lambda v, k: v.lower() != "private" and k.lower() == "sub", lambda v, k: v.lower() != "private", lambda v, k: True):
        for visibility, kind, name in subs:
            if want(visibility, kind):
                return name
    return ""


def _vba_name_to_title(name: str) -> str:
    """ListLinksWithDetails -> 列出連結明細；認識嘅字唔夠就保留英文。"""
    words = re.findall(r"UTF8|URLs?|[A-Z]+(?![a-z])|[A-Z]?[a-z]+|\d+", name.replace("_", " "))
    words = [w for w in words if w.lower() not in VBA_SKIP_WORDS]
    if not words:
        return ""
    known = [w.lower() in VBA_WORDS for w in words]
    # 大寫縮寫（PDF、JE、HKD）可以保留；其他字唔識就成句用英文
    if not any(known) or not all(k or w.isupper() or w.isdigit() for k, w in zip(known, words)):
        return " ".join(words)
    out = ""
    for w in words:
        zh = VBA_WORDS.get(w.lower())
        out += zh if zh else f" {w} "
    return re.sub(r"\s+", " ", out).strip()


def _vba_comment_summary(code: str) -> str:
    """由檔頭註解抽出第一段描述，略過分隔線、檔名同欄位清單。"""
    lines = []
    for raw in code.splitlines()[:60]:
        s = raw.strip()
        if re.match(r"(Attribute\s+VB_Name|Option\s+)", s, re.I) or re.match(r"'\s*@\w+\s*:", s):
            continue
        if s and not s.startswith("'"):
            if lines or not re.match(r"((Public|Private|Friend|Static)\s+)*(Sub|Function)\b", s, re.I):
                break
            continue  # 註解可能寫喺 Sub 宣告下面
        text = s.lstrip("'").strip()
        if not re.search(r"[A-Za-z\u4e00-\u9fff]", text) or re.match(r"[-=*_#~]{3,}", text):
            if lines:
                break
            continue
        if re.match(r"(mod_\w+|module|author|date|version|created|updated|作者|日期|版本)\b", text, re.I):
            continue
        if re.search(r"\b(row|col(umn)?)\s*\w*\s*=|^(ActiveSheet|Select)\b|:$", text, re.I):
            if lines:
                break
            continue
        if lines and re.match(r"(input|output|usage|note|setup|how to|step|col(umn)?\b|row\b|\d+[.)]|[-*•])", text, re.I):
            break
        lines.append(text)
        if len(lines) == 6 or re.search(r"[.。!！]$", text):
            break
    summary = " ".join(lines)
    if len(summary) > 200:
        summary = summary[:200].rsplit(" ", 1)[0] + "…"
    return summary if len(summary) >= 8 else ""


def suggest_vba_name(code: str, current_name: str = "") -> dict:
    """根據 VBA 程式碼建議檔名、標題、分類、用途說明與標籤；檔頭已有 @ 標籤就優先採用。"""
    from vba_manager import VBA_CATEGORIES, extract_vba_io_spec

    code = code or ""
    header = {
        k.lower(): v.strip()
        for k, v in re.findall(r"^[ \t]*'[ \t]*@(\w+)[ \t]*:[ \t]*(\S.*)$", "\n".join(code.splitlines()[:30]), re.M)
    }
    main_sub = _vba_main_sub(code)
    sub_name = main_sub or "AccountingMacro"
    comment = _vba_comment_summary(code)

    # 巨集名、檔名同註解最能代表用途，比程式碼內文重要
    split_camel = re.sub(r"([a-z])([A-Z])", r"\1 \2", f"{main_sub} {Path(current_name).stem}").replace("_", " ")
    split_camel = re.sub(r"\bmod (Recon|Closing|Files|Clean|Export|Util|Web|Chart)\b", "", split_camel, flags=re.I)
    name_text = f"{split_camel} {header.get('title', '')}".lower()
    comment_text = f"{header.get('summary', '')} {comment}".lower()
    body = re.sub(r"^\s*'\s*@.*$", "", code, flags=re.M).lower()

    def has(keyword: str, text: str) -> bool:
        return bool(re.search(rf"(?<![a-z]){re.escape(keyword)}(?![a-z])", text))

    scores = {
        cat: sum(6 * has(k, name_text) + 2 * has(k, comment_text) + 0.5 * has(k, body) for k in keywords)
        for cat, (_, _, keywords) in VBA_CATEGORY_RULES.items()
    }
    if re.search(r"activedocument|word\.application", body):
        scores["export"] += 4  # Word 巨集多數係文件輸出
    best = max(scores, key=scores.get)
    category = header.get("category", "").lower()
    known = {c["id"]: c["label"] for c in VBA_CATEGORIES}
    if category not in known:
        category = best if scores[best] else "cleaning"
    cat_code, base_tag, _ = VBA_CATEGORY_RULES.get(category, ("Custom", known[category], ()))
    if not scores[best] and "category" not in header:
        cat_code, base_tag = "Util", "通用"

    title = header.get("title", "")
    if not title and sub_name.lower() not in GENERIC_SUBS:
        title = _vba_name_to_title(main_sub)
    if not title:
        title = comment if comment and len(comment) <= 36 else f"VBA 工具 ({sub_name})"

    summary = header.get("summary") or comment
    if not summary:
        io = extract_vba_io_spec(code)
        summary = f"{title}。輸入：{io['input_summary']}。結果：{io['output_summary']}。"

    tags = [x.strip() for x in re.split(r"[,，]", header.get("tags", "")) if x.strip()]
    if not tags:
        tags = [base_tag] + [tag for tag, pattern in VBA_TOPIC_TAGS if re.search(pattern, f"{name_text}\n{comment_text}\n{body}")][:3]

    clean_sub = re.sub(r"[^A-Za-z0-9]", "", sub_name)[:24] or "Macro"
    vb_name = f"mod_{cat_code}_{clean_sub}"
    return {
        "kind": "vba",
        "filename": f"{vb_name}.bas",
        "vb_name": vb_name,
        "title": title,
        "category": category,
        "summary": summary,
        "tags": tags,
        "reason": f"偵測到 Sub `{sub_name}` 及分類 `{cat_code}`",
    }


def detect_kind_and_suggest(code: str, current_name: str = "", kind: str = "auto") -> dict:
    if kind == "vba" or (kind == "auto" and (current_name.lower().endswith(".bas") or re.search(r"^\s*(Option\s+Explicit|Attribute\s+VB_Name|Sub\s+\w+)", code or "", re.I | re.M))):
        return suggest_vba_name(code, current_name)
    return suggest_python_name(code, current_name)
