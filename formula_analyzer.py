"""
Excel 公式分析與建議工具（純本地規則，免 API 費）
支援：函數中文解釋、括號平衡檢查、嵌套深度、跨表參照偵測、優化防呆建議、常用會計公式庫。
"""
import re

FUNCTION_DOCS = {
    "IF": ("條件判斷", "如果條件成立回傳值 A，否則回傳值 B。"),
    "IFS": ("多條件判斷", "依次檢查多個條件，回傳第一個成立嘅結果（比多層 IF 清晰）。"),
    "AND": ("同時成立", "所有條件都係 TRUE 先回傳 TRUE。"),
    "OR": ("其中一個成立", "只要任何一個條件係 TRUE 就回傳 TRUE。"),
    "NOT": ("邏輯反轉", "將 TRUE 變 FALSE，FALSE 變 TRUE。"),
    "IFERROR": ("錯誤攔截", "如果公式出錯（如 #N/A、#DIV/0!），自動回傳指定預設值。"),
    "IFNA": ("#N/A 攔截", "只攔截 #N/A 錯誤，其他真正錯誤會照樣顯示方便查錯。"),
    "SUM": ("加總", "將指定儲存格或範圍數值相加。"),
    "SUMIF": ("單條件加總", "按一個條件將對應範圍嘅數字加總。"),
    "SUMIFS": ("多條件加總", "按多個條件（如月份 + 科目 + 部門）加總，會計最常用。"),
    "SUMPRODUCT": ("乘積加總", "將多組範圍逐行相乘後加總，適合加權平均或多條件核對。"),
    "COUNT": ("計數（數字）", "計算範圍內包含數字嘅儲存格數目。"),
    "COUNTA": ("計數（非空）", "計算範圍內唔係空白嘅儲存格數目。"),
    "COUNTIF": ("單條件計數", "按一個條件計算符合筆數（常用於檢查重複）。"),
    "COUNTIFS": ("多條件計數", "按多個條件計算符合筆數。"),
    "AVERAGE": ("平均值", "計算範圍內數值嘅平均數。"),
    "AVERAGEIF": ("條件平均", "按條件計算平均值。"),
    "MAX": ("最大值", "回傳範圍內最大嘅數字。"),
    "MIN": ("最小值", "回傳範圍內最小嘅數字。"),
    "VLOOKUP": ("垂直查詢", "喺表格最左欄搵關鍵字，回傳指定第 N 欄數值。"),
    "HLOOKUP": ("水平查詢", "喺表格最頂行搵關鍵字，回傳指定第 N 行數值。"),
    "XLOOKUP": ("新版萬能查詢", "支援向左/向右查、預設搵唔到嘅值，比 VLOOKUP 更穩陣。"),
    "INDEX": ("座標取值", "按行號同列號回傳範圍內指定位置嘅數值。"),
    "MATCH": ("搵位置", "搵出指定值喺範圍入面排第幾。"),
    "OFFSET": ("動態偏移", "按位移回傳參考範圍（注意：易失性函數，過多會拖慢 Excel）。"),
    "INDIRECT": ("間接參照", "將文字轉成儲存格參考（注意：易失性函數且難以追蹤依賴）。"),
    "ROUND": ("四捨五入", "將數字四捨五入至指定小數位（財務對數必備，減低浮點誤差）。"),
    "ROUNDUP": ("無條件進位", "向上進位至指定小數位。"),
    "ROUNDDOWN": ("無條件捨去", "向下捨去至指定小數位。"),
    "ABS": ("絕對值", "將負數轉為正數（常用於比較差異大小）。"),
    "DATE": ("組成日期", "用年、月、日數字組成真正 Excel 日期。"),
    "EOMONTH": ("月底日期", "計算指定月份前後 N 個月嘅最後一日（月結超好用）。"),
    "EDATE": ("加減月份", "計算指定日期前後 N 個月嘅同一日。"),
    "DATEDIF": ("日期差距", "計算兩個日期間隔嘅年數、月數或日數。"),
    "YEAR": ("取年份", "由日期抽取年份。"),
    "MONTH": ("取月份", "由日期抽取月份。"),
    "DAY": ("取日", "由日期抽取日期號。"),
    "TEXT": ("格式轉文字", "將數字或日期按格式（如 yyyy-mm）轉成文字。"),
    "VALUE": ("文字轉數字", "將看似數字嘅文字轉成真正數值。"),
    "TRIM": ("去多餘空格", "移除文字前後同重複空格（ERP 匯出清理必備）。"),
    "LEFT": ("左邊截字", "由文字左邊起抽取指定字數。"),
    "RIGHT": ("右邊截字", "由文字右邊起抽取指定字數。"),
    "MID": ("中間截字", "由指定位置抽取指定長度嘅文字。"),
    "LEN": ("字元長度", "計算文字總字數。"),
    "SUBSTITUTE": ("取代文字", "將文字內指定字串替換成新字串。"),
    "CONCAT": ("合併文字", "將多個文字或儲存格連接埋一齊。"),
    "TEXTJOIN": ("分隔符連接", "用指定分隔符（如逗號）連接多格文字並自動跳過空格。"),
    "UNIQUE": ("動態去重", "Excel 365：自動列出唯一值清單。"),
    "FILTER": ("動態篩選", "Excel 365：按條件動態抽出符合嘅資料列。"),
    "SORT": ("動態排序", "Excel 365：將結果自動排序。"),
    "SUBTOTAL": ("小計（忽略篩選）", "只計算可見列嘅合計/計數（配合 AutoFilter 使用）。"),
    "AGGREGATE": ("進階彙總", "類似 SUBTOTAL，但可以同時忽略錯誤值同隱藏列。"),
    "NPV": ("淨現值", "根據折現率計算未來現金流淨現值。"),
    "IRR": ("內部報酬率", "計算一系列現金流嘅內部報酬率。"),
    "PMT": ("每期還款額", "計算貸款/租賃每期定額還款（IFRS 16 / 貸款表常用）。"),
}

FORMULA_TEMPLATES = [
    {
        "title": "XLOOKUP 安全查詢（搵唔到顯示 0）",
        "category": "查詢對數",
        "formula": '=XLOOKUP(A2, GL!A:A, GL!D:D, 0)',
        "desc": "替代 VLOOKUP，唔怕插欄錯位，亦唔會彈 #N/A。",
        "tags": ["lookup", "對數", "xlookup", "查詢"],
    },
    {
        "title": "INDEX / MATCH 萬能查詢（舊版 Excel 兼容）",
        "category": "查詢對數",
        "formula": '=IFERROR(INDEX(Sheet2!$D$2:$D$1000, MATCH(A2, Sheet2!$A$2:$A$1000, 0)), 0)',
        "desc": "支援向左查、唔限欄位順序，公司用舊版 Office 都行得。",
        "tags": ["index", "match", "lookup", "對數", "兼容"],
    },
    {
        "title": "雙表對數差異檢查（保留 2 位小數）",
        "category": "查詢對數",
        "formula": '=IF(ABS(ROUND(C2-D2, 2))=0, "OK", "DIFF: " & TEXT(C2-D2, "#,##0.00"))',
        "desc": "用 ROUND 消除浮點誤差，一眼睇出有冇對數差異。",
        "tags": ["對數", "reconcile", "差異", "round"],
    },
    {
        "title": "檢查發票號碼是否重複",
        "category": "資料清理",
        "formula": '=IF(COUNTIF($B$2:$B$1000, B2)>1, "重複", "唯一")',
        "desc": "快速標示重複入賬嘅 Invoice No. 或 Ref No.。",
        "tags": ["重複", "duplicate", "countif", "發票"],
    },
    {
        "title": "多條件月份 + 科目加總 (SUMIFS)",
        "category": "月結報表",
        "formula": '=SUMIFS(GL!$D$2:$D$5000, GL!$A$2:$A$5000, ">="&EOMONTH($A$1,-1)+1, GL!$A$2:$A$5000, "<="&EOMONTH($A$1,0), GL!$B$2:$B$5000, B2)',
        "desc": "按指定月份起止日期同會計科目自動加總 GL 明細。",
        "tags": ["sumifs", "月結", "gl", "條件加總", "eomonth"],
    },
    {
        "title": "AR / AP 帳齡分組 (0-30 / 31-60 / 61-90 / 90+)",
        "category": "月結報表",
        "formula": '=IFS(C2<=0,"Current", C2<=30,"1-30 Days", C2<=60,"31-60 Days", C2<=90,"61-90 Days", TRUE,"90+ Days")',
        "desc": "假設 C2 係逾期日數，清晰分組唔使寫多層巢狀 IF。",
        "tags": ["aging", "帳齡", "ifs", "ar", "ap"],
    },
    {
        "title": "安全毛利率 / 百分比計算（防 #DIV/0!）",
        "category": "財務分析",
        "formula": '=IFERROR((B2-C2)/B2, 0)',
        "desc": "營收係 0 時自動回傳 0，唔會整爛成張報表。",
        "tags": ["毛利率", "iferror", "除零", "比率"],
    },
    {
        "title": "YoY / MoM 變動百分比（兼防負數基期）",
        "category": "財務分析",
        "formula": '=IFERROR((C2-B2)/ABS(B2), 0)',
        "desc": "去年基期係負數時用 ABS(B2) 計算更準確直觀。",
        "tags": ["yoy", "mom", "變動", "比較", "abs"],
    },
    {
        "title": "清理 ERP 匯出多餘空格及不可見空白",
        "category": "資料清理",
        "formula": '=TRIM(SUBSTITUTE(A2, CHAR(160), " "))',
        "desc": "解決 VLOOKUP / MATCH 睇落一樣但對唔到嘅經典問題。",
        "tags": ["trim", "清理", "空格", "erp", "char"],
    },
    {
        "title": "只加總篩選後可見列（配合 AutoFilter）",
        "category": "月結報表",
        "formula": '=SUBTOTAL(9, D2:D5000)',
        "desc": "篩選部門或供應商時自動只計出睇到嗰批嘅總數。",
        "tags": ["subtotal", "篩選", "小計", "filter"],
    },
    {
        "title": "動態取出唯一供應商清單 (Excel 365)",
        "category": "資料清理",
        "formula": '=SORT(UNIQUE(FILTER(A2:A1000, A2:A1000<>"")))',
        "desc": "自動去重、過濾空格並按字母排序。",
        "tags": ["unique", "filter", "sort", "去重", "365"],
    },
    {
        "title": "按月底自動推算下月月底 (EOMONTH)",
        "category": "日期計算",
        "formula": '=EOMONTH(A2, 1)',
        "desc": "輸入 2026-12-01 自動出 2027-01-31，排折舊/攤銷表必備。",
        "tags": ["eomonth", "月底", "日期", "攤銷"],
    },
    # --- 擴充 20 條會計高頻範本 ---
    {
        "title": "SUMPRODUCT 加權平均單價 / 利率",
        "category": "財務分析",
        "formula": '=IFERROR(SUMPRODUCT(B2:B100, C2:C100)/SUM(B2:B100), 0)',
        "desc": "B 欄數量/本金，C 欄單價/利率，一格直接出加權平均。",
        "tags": ["sumproduct", "加權平均", "存貨", "利率"],
    },
    {
        "title": "計算兩日之間工作日數 (NETWORKDAYS)",
        "category": "日期計算",
        "formula": '=NETWORKDAYS(A2, B2, $H$2:$H$20)',
        "desc": "扣除週末同 $H$2:$H$20 公眾假期，計月結/審計實際工作天。",
        "tags": ["networkdays", "工作日", "假期", "日期"],
    },
    {
        "title": "IFRS 16 / 貸款每期定額還款 (PMT)",
        "category": "財務分析",
        "formula": '=-PMT(B2/12, B3*12, B4)',
        "desc": "B2=年利率，B3=年期，B4=貸款本金，出每月供款額（正數顯示）。",
        "tags": ["pmt", "ifrs16", "貸款", "租賃"],
    },
    {
        "title": "淨現值計算 (NPV，含期初投資)",
        "category": "財務分析",
        "formula": '=B1 + NPV(B2, C2:C6)',
        "desc": "B1=第 0 期投入（負數），B2=折現率，C2:C6=未來現金流。",
        "tags": ["npv", "投資評估", "折現"],
    },
    {
        "title": "內部報酬率 (IRR)",
        "category": "財務分析",
        "formula": '=IFERROR(IRR(C1:C6), "N/A")',
        "desc": "C1 為負數初期投資，C2:C6 為各期回報，快速評估項目回報。",
        "tags": ["irr", "回報率", "財務分析"],
    },
    {
        "title": "條件格式：逾期未付款整行標紅",
        "category": "條件格式",
        "formula": '=AND($D2<TODAY(), $E2<>"Paid")',
        "desc": "選取 $A$2:$G$500 套用條件格式；D=到期日，E=付款狀態。",
        "tags": ["條件格式", "逾期", "標紅", "ar", "ap"],
    },
    {
        "title": "條件格式：重複發票整行高亮",
        "category": "條件格式",
        "formula": '=AND($B2<>"", COUNTIF($B$2:$B$1000, $B2)>1)',
        "desc": "選取整張表套用，自動標黃所有重複 Invoice No. 嘅列。",
        "tags": ["條件格式", "重複", "發票", "高亮"],
    },
    {
        "title": "條件格式：週末入帳交易抽查高亮",
        "category": "條件格式",
        "formula": '=WEEKDAY($A2, 2)>5',
        "desc": "Audit 常用：A 欄係過賬日期，星期六日自動標色。",
        "tags": ["條件格式", "週末", "audit", "抽查"],
    },
    {
        "title": "文字格式數字安全轉真正數值",
        "category": "資料清理",
        "formula": '=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(TRIM(A2),",",""),"HK$","")), 0)',
        "desc": "清除千分位、HK$ 同空格後轉成可用嚟加總嘅數字。",
        "tags": ["value", "文字轉數字", "清理", "hkd"],
    },
    {
        "title": "尾置負號數字轉換 (如 1,234.56-)",
        "category": "資料清理",
        "formula": '=IF(RIGHT(TRIM(A2),1)="-", -VALUE(LEFT(TRIM(A2),LEN(TRIM(A2))-1)), VALUE(A2))',
        "desc": "常見 SAP / ERP 匯出負號喺右邊，一條公式轉返正常負數。",
        "tags": ["erp", "負號", "清理", "sap"],
    },
    {
        "title": "萬用字元條件加總 (模糊包含關鍵字)",
        "category": "查詢對數",
        "formula": '=SUMIF(B2:B1000, "*"&E1&"*", D2:D1000)',
        "desc": "只要 B 欄摘要包含 E1 關鍵字（如 BANK CHARGE）就加總 D 欄。",
        "tags": ["sumif", "萬用字元", "模糊", "銀行"],
    },
    {
        "title": "只攔截 #N/A 保留其他真錯誤 (IFNA)",
        "category": "查詢對數",
        "formula": '=IFNA(VLOOKUP(A2, GL!$A$2:$D$1000, 4, FALSE), "未配對")',
        "desc": "比 IFERROR 安全，唔會偷偷食咗 #REF! 或 #DIV/0! 嘅真 bug。",
        "tags": ["ifna", "iferror", "查詢", "防呆"],
    },
    {
        "title": "忽略錯誤值加總 (AGGREGATE)",
        "category": "月結報表",
        "formula": '=AGGREGATE(9, 6, D2:D5000)',
        "desc": "9=SUM，6=忽略範圍內錯誤值（如 #N/A），唔使先逐格清錯。",
        "tags": ["aggregate", "忽略錯誤", "加總"],
    },
    {
        "title": "找出欄內最後一筆非空數值",
        "category": "查詢對數",
        "formula": '=LOOKUP(2, 1/(D2:D5000<>""), D2:D5000)',
        "desc": "自動抓出銀行結餘表最尾一行最新結餘（舊版 Excel 通用）。",
        "tags": ["lookup", "最後一筆", "結餘"],
    },
    {
        "title": "安全保留 2 位小數防尾數誤差",
        "category": "月結報表",
        "formula": '=ROUND(SUM(D2:D100), 2)',
        "desc": "月結對 TB 必備，避免 0.0000001 浮點數令差額欄唔係 0。",
        "tags": ["round", "尾數", "tb", "浮點"],
    },
    {
        "title": "計算月數差距 (DATEDIF)",
        "category": "日期計算",
        "formula": '=DATEDIF(A2, B2, "m") + 1',
        "desc": "計 Prepayment / 合約起止日總共涵蓋幾多個月份（含首尾月）。",
        "tags": ["datedif", "月數", "prepayment", "攤銷"],
    },
    {
        "title": "加減指定月份 (EDATE)",
        "category": "日期計算",
        "formula": '=EDATE(A2, 12)',
        "desc": "計算 12 個月後嘅合約續約日或保險到期日。",
        "tags": ["edate", "日期", "續約", "到期"],
    },
    {
        "title": "用逗號合併同組備註 (TEXTJOIN)",
        "category": "資料清理",
        "formula": '=TEXTJOIN(", ", TRUE, IF(A2:A100=E2, B2:B100, ""))',
        "desc": "Excel 365：將同一發票號嘅多行摘要合併成一格顯示。",
        "tags": ["textjoin", "合併", "文字", "365"],
    },
    {
        "title": "多選項對照 (SWITCH 替代多層 IF)",
        "category": "查詢對數",
        "formula": '=SWITCH(A2, "HKD",1, "USD",7.78, "EUR",8.45, "RMB",1.07, 0)',
        "desc": "將幣別或代碼直接對照數值，比巢狀 IF 乾淨好多。",
        "tags": ["switch", "幣別", "對照", "簡化"],
    },
    {
        "title": "必填欄位漏填檢查 (ISBLANK / 組合提示)",
        "category": "資料清理",
        "formula": '=IF(OR(A2="", B2="", D2=""), "漏填必填欄", "OK")',
        "desc": "入 ERP 前快速掃描有冇漏填日期、科目或金額。",
        "tags": ["檢查", "空白", "or", "erp"],
    },
]


def _strip_strings(formula: str) -> str:
    """移除雙引號內嘅文字，避免誤判函數名或括號。"""
    return re.sub(r'"(?:""|[^"])*"', '""', formula)


def _max_nesting_depth(clean_formula: str) -> int:
    depth = 0
    max_d = 0
    for ch in clean_formula:
        if ch == "(":
            depth += 1
            if depth > max_d:
                max_d = depth
        elif ch == ")":
            depth = max(0, depth - 1)
    return max_d


def analyze_formula(raw_formula: str) -> dict:
    """分析單條 Excel 公式並回傳結構化中文說明同優化建議。"""
    f = (raw_formula or "").strip()
    if not f:
        return {"ok": False, "error": "請輸入一條 Excel 公式（例如 =IFERROR(VLOOKUP(A2,B:C,2,FALSE),0)）"}
    if not f.startswith("="):
        f = "=" + f

    clean = _strip_strings(f)

    # 1. Parentheses balance check
    open_cnt = clean.count("(")
    close_cnt = clean.count(")")
    paren_diff = open_cnt - close_cnt
    paren_ok = paren_diff == 0

    # 2. Nesting depth
    nesting_depth = _max_nesting_depth(clean)
    if nesting_depth <= 2:
        complexity = "簡單"
    elif nesting_depth <= 4:
        complexity = "中等"
    else:
        complexity = "偏複雜（建議拆開輔助欄）"

    # 3. Extract functions used
    fn_names = []
    seen_fn = set()
    for m in re.finditer(r"\b([A-Z][A-Z0-9_.]+)\s*\(", clean, re.IGNORECASE):
        name = m.group(1).upper()
        if name not in seen_fn:
            seen_fn.add(name)
            short, desc = FUNCTION_DOCS.get(name, ("Excel 函數", "標準或自訂 Excel 函數。"))
            fn_names.append({"name": name, "label": short, "desc": desc})

    # 4. Extract cell/range references & cross-sheet references
    cross_sheets = sorted(set(re.findall(r"(?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fff]+)!", clean)))
    refs = []
    seen_refs = set()
    for m in re.finditer(
        r"(?:(?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fff]+)!)?\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}",
        clean,
    ):
        r = m.group(0)
        if r not in seen_refs:
            seen_refs.add(r)
            refs.append(r)

    # 5. Smart optimization & safety suggestions
    suggestions = []
    if not paren_ok:
        if paren_diff > 0:
            suggestions.append(f"括號唔平衡：少咗 {paren_diff} 個右括號 `)`。")
        else:
            suggestions.append(f"括號唔平衡：多咗 {abs(paren_diff)} 個右括號 `)`。")

    if "VLOOKUP" in seen_fn:
        if "FALSE" not in clean.upper() and ",0)" not in clean.replace(" ", ""):
            suggestions.append("VLOOKUP 未見明確 `FALSE` / `0` 精確配對參數，會計對數好容易查錯數！")
        suggestions.append("建議考慮升級為 `XLOOKUP`（防插欄錯位），或舊版用 `INDEX / MATCH` 取代 `VLOOKUP`。")

    if ("VLOOKUP" in seen_fn or "MATCH" in seen_fn or "/" in clean) and not ({"IFERROR", "IFNA"} & seen_fn):
        suggestions.append("公式包含查詢或除法，建議外層加上 `IFERROR(..., 0)` 防止出現 `#N/A` 或 `#DIV/0!`。")

    if "INDIRECT" in seen_fn or "OFFSET" in seen_fn:
        suggestions.append("偵測到易失性函數 (`INDIRECT` / `OFFSET`)，每次改任何格都會重算，大表容易拖慢 Excel。")

    if re.search(r"\b[A-Z]{1,3}:[A-Z]{1,3}\b", clean):
        suggestions.append("偵測到整欄參照（如 `A:A`），如果表格行數好多，建議改成固定範圍（如 `$A$2:$A$5000`）提升速度。")

    if clean.upper().count("IF(") >= 3 and "IFS" not in seen_fn:
        suggestions.append("偵測到 3 層或以上巢狀 `IF()`，建議改用 `IFS()` 或獨立 Mapping 表更易維護。")

    if any(k in seen_fn for k in ("SUM", "SUMIF", "SUMIFS")) and "ROUND" not in seen_fn and ("/" in clean or "*" in clean):
        suggestions.append("涉及乘除後加總嘅財務金額，建議留意浮點尾數誤差，需要時包一層 `ROUND(..., 2)`。")

    if not suggestions:
        suggestions.append("公式結構乾淨清晰，未發現明顯風險！")

    return {
        "ok": True,
        "formula": f,
        "paren_ok": paren_ok,
        "open_parens": open_cnt,
        "close_parens": close_cnt,
        "nesting_depth": nesting_depth,
        "complexity": complexity,
        "functions": fn_names,
        "refs": refs[:20],
        "cross_sheets": [s.rstrip("!") for s in cross_sheets],
        "suggestions": suggestions,
    }


def list_formula_templates(q: str = "") -> list[dict]:
    ql = (q or "").strip().lower()
    if not ql:
        return FORMULA_TEMPLATES
    return [
        t
        for t in FORMULA_TEMPLATES
        if ql in t["title"].lower()
        or ql in t["desc"].lower()
        or ql in t["formula"].lower()
        or ql in t["category"].lower()
        or any(ql in tag.lower() for tag in t["tags"])
    ]


def _col_letter_to_index(col: str) -> int:
    idx = 0
    for ch in col.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _index_to_col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(rem + ord("A")) + res
    return res


def autofix_formula(raw_formula: str, action: str = "fix_parens") -> dict:
    """一鍵自動修復／優化 Excel 公式（免 API）。"""
    f = (raw_formula or "").strip()
    if not f:
        return {"ok": False, "error": "請先輸入一條公式"}
    if not f.startswith("="):
        f = "=" + f

    if action == "fix_parens":
        clean = _strip_strings(f)
        diff = clean.count("(") - clean.count(")")
        if diff > 0:
            fixed = f + (")" * diff)
            msg = f"已自動喺結尾補返 {diff} 個右括號 `)`。"
        elif diff < 0:
            excess = abs(diff)
            fixed = f
            removed = 0
            while removed < excess and fixed.endswith(")"):
                fixed = fixed[:-1]
                removed += 1
            msg = f"已移除尾端多餘嘅 {removed} 個右括號 `)`。"
        else:
            fixed = f
            msg = "括號本身已經平衡，無需修改。"
        return {"ok": True, "formula": fixed, "message": msg}

    if action == "wrap_iferror":
        if re.match(r"^=IFERROR\(", f, re.IGNORECASE):
            return {"ok": True, "formula": f, "message": "公式外層已經包咗 IFERROR。"}
        inner = f[1:]
        fixed = f"=IFERROR({inner}, 0)"
        return {"ok": True, "formula": fixed, "message": "已於外層自動包上 `IFERROR(..., 0)` 防止 #N/A / #DIV/0!。"}

    if action in ("vlookup_to_xlookup", "vlookup_to_index_match"):
        m = re.match(
            r"^(?:=IFERROR\()?\s*=?\s*VLOOKUP\(\s*([^,]+)\s*,\s*((?:'[^']+'!|[A-Za-z0-9_\u4e00-\u9fff]+!)?\$?([A-Z]+)(\$?\d*):\$?([A-Z]+)(\$?\d*))\s*,\s*(\d+)\s*(?:,\s*[^)]+)?\)",
            f,
            re.IGNORECASE,
        )
        if not m:
            return {"ok": False, "error": "未能自動拆解呢條 VLOOKUP 結構（請確認格式係 =VLOOKUP(值, 範圍, 欄號, FALSE)）。"}
        lookup_val = m.group(1).strip()
        full_rng = m.group(2).strip()
        start_col = m.group(3).upper()
        start_row = m.group(4)
        end_row = m.group(6)
        col_idx = int(m.group(7))
        sheet_prefix = full_rng.split("!")[0] + "!" if "!" in full_rng else ""
        has_dollar = "$" in full_rng.split("!")[-1].split(":")[0]
        d = "$" if has_dollar else ""
        target_col = _index_to_col_letter(_col_letter_to_index(start_col) + col_idx - 1)
        rng_lookup = f"{sheet_prefix}{d}{start_col}{start_row}:{d}{start_col}{end_row}"
        rng_return = f"{sheet_prefix}{d}{target_col}{start_row}:{d}{target_col}{end_row}"

        if action == "vlookup_to_xlookup":
            fixed = f"=XLOOKUP({lookup_val}, {rng_lookup}, {rng_return}, 0)"
            return {"ok": True, "formula": fixed, "message": "已轉換為新版 `XLOOKUP`（防插欄錯位 + 預設找不到顯示 0）。"}
        else:
            fixed = f"=IFERROR(INDEX({rng_return}, MATCH({lookup_val}, {rng_lookup}, 0)), 0)"
            return {"ok": True, "formula": fixed, "message": "已轉換為舊版兼容嘅 `INDEX / MATCH` 並包上 `IFERROR`。"}

    return {"ok": False, "error": f"不支援嘅修復動作：{action}"}
