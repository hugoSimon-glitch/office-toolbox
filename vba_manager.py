"""
VBA 模組庫管理器（整合自 VBA Store）
自動掃描 vba_store/store/**/*.bas，解析 @Title / @Category / @Summary 等標頭、
執行 VBA 品質檢查，並讀取對應嘅中文說明檔 vba_store/docs/*.md。
"""
import re
import uuid
from datetime import datetime
from pathlib import Path

import tool_specs
from json_store import read_json, write_json

BASE_DIR = Path(__file__).resolve().parent
VBA_ROOT = BASE_DIR / "vba_store"
VBA_STORE_DIR = VBA_ROOT / "store"
VBA_DOCS_DIR = VBA_ROOT / "docs"
VBA_SUGGEST_PATH = VBA_ROOT / "suggest" / "suggestions.json"
VBA_TEMPLATE_PATH = VBA_ROOT / "workspace" / "_TEMPLATE_Draft.bas"

VBA_BUILTIN_CATEGORIES = [
    {"id": "uat", "label": "UAT 測試", "icon": "🧪"},
    {"id": "reconciliation", "label": "核對數 / 對賬", "icon": "🔍"},
    {"id": "closing", "label": "月結 / 報表排版", "icon": "📑"},
    {"id": "files", "label": "合併 / 拆分檔案", "icon": "🗂️"},
    {"id": "cleaning", "label": "資料清理 / 去重", "icon": "🧹"},
    {"id": "export", "label": "PDF / Outlook Draft", "icon": "📤"},
]
VBA_CUSTOM_CATS_PATH = VBA_SUGGEST_PATH.parent / "categories.json"  # 自訂分類；放呢度先會連埋備份
RESERVED_CAT_IDS = {"all", "word"}
VBA_CATEGORIES: list[dict] = []  # 內置 + 自訂；其他檔案直接 import，所以只會原地更新
VBA_CAT_LABELS: dict[str, str] = {}


def reload_vba_categories() -> list[dict]:
    builtin_ids = {c["id"] for c in VBA_BUILTIN_CATEGORIES}
    custom = [
        {"id": c["id"], "label": c["label"], "icon": c.get("icon") or "🏷️", "custom": True}
        for c in read_json(VBA_CUSTOM_CATS_PATH, [])
        if c.get("id") and c.get("label") and c["id"] not in builtin_ids | RESERVED_CAT_IDS
    ]
    VBA_CATEGORIES[:] = VBA_BUILTIN_CATEGORIES + custom
    VBA_CAT_LABELS.clear()
    VBA_CAT_LABELS.update({c["id"]: f"{c['icon']} {c['label']}" for c in VBA_CATEGORIES})
    return VBA_CATEGORIES


reload_vba_categories()


def add_vba_category(label: str, icon: str = "") -> dict:
    """新增自訂分類；名稱唔正確或者重複就 raise ValueError。"""
    label = " ".join((label or "").split())
    icon = "".join((icon or "").split())[:8]
    if not label or len(label) > 30:
        raise ValueError("分類名稱要有 1 至 30 個字")
    reload_vba_categories()
    if label.casefold() in {c["label"].casefold() for c in VBA_CATEGORIES} | {c["id"] for c in VBA_CATEGORIES} | RESERVED_CAT_IDS:
        raise ValueError(f"已經有「{label}」呢個分類")
    slug = re.sub(r"[^a-z0-9]+", "_", label.lower()).strip("_")
    # 分類 ID 會做資料夾名，所以只用英數；中文名就用隨機編號
    base = f"c_{slug[:24]}" if slug else f"c_{uuid.uuid4().hex[:6]}"
    used, cat_id, n = {c["id"] for c in VBA_CATEGORIES}, base, 2
    while cat_id in used:
        cat_id, n = f"{base}_{n}", n + 1
    cat = {"id": cat_id, "label": label, "icon": icon or "🏷️"}
    write_json(VBA_CUSTOM_CATS_PATH, [*read_json(VBA_CUSTOM_CATS_PATH, []), cat])
    reload_vba_categories()
    return cat


def delete_vba_category(cat_id: str) -> None:
    """刪除自訂分類；仲有模組或者建議用緊就唔准刪。"""
    if cat_id not in {c["id"] for c in reload_vba_categories() if c.get("custom")}:
        raise ValueError("只可以刪除自己加嘅分類")
    mods = len(list_vba_modules(category=cat_id))
    ideas = sum(x.get("category") == cat_id for x in read_json(VBA_SUGGEST_PATH, []))
    if mods or ideas:
        raise ValueError(f"呢個分類仲有 {mods} 個模組、{ideas} 個建議，請先改去其他分類")
    write_json(VBA_CUSTOM_CATS_PATH, [c for c in read_json(VBA_CUSTOM_CATS_PATH, []) if c.get("id") != cat_id])
    reload_vba_categories()


def _parse_header(code: str, fallback_title: str, fallback_cat: str) -> dict:
    meta = {
        "title": fallback_title,
        "category": fallback_cat,
        "summary": "",
        "tags": [],
        "status": "ready",
        "updated": "",
        "vb_name": fallback_title,
        "app": "Excel",
        "macro": "",
        "covers": "",
    }
    for line in code.splitlines()[:30]:
        m_name = re.match(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"', line, re.IGNORECASE)
        if m_name:
            meta["vb_name"] = m_name.group(1)
            continue
        m_tag = re.match(r"^\s*'\s*@(\w+)\s*:\s*(.+)$", line)
        if m_tag:
            key = m_tag.group(1).lower()
            val = m_tag.group(2).strip()
            if key == "title":
                meta["title"] = val
            elif key == "category":
                meta["category"] = val.lower()
            elif key == "summary":
                meta["summary"] = val
            elif key == "tags":
                meta["tags"] = [t.strip() for t in re.split(r"[,，]", val) if t.strip()]
            elif key == "status":
                meta["status"] = val.lower()
            elif key == "updated":
                meta["updated"] = val
            elif key == "app":
                meta["app"] = val
            elif key == "macro":
                meta["macro"] = val
            elif key == "covers":
                meta["covers"] = val
    # Fallback detection for Macro & App
    if not meta["macro"]:
        macros = re.findall(r"^\s*Public\s+Sub\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(", code, re.MULTILINE | re.IGNORECASE)
        meta["macro"] = " / ".join(macros[:4])
    if "ActiveDocument" in code or "*** WORD module ***" in code:
        meta["app"] = "Word"
    return meta


def _extract_private_consts(code: str) -> list[str]:
    return [ln.strip() for ln in code.splitlines()[:90] if re.match(r"^\s*Private\s+Const\s+", ln, re.IGNORECASE)]


def _extract_vba_comment_doc(code: str) -> str:
    doc_lines = []
    started = False
    for ln in code.splitlines()[:65]:
        s = ln.strip()
        if not s:
            if started:
                doc_lines.append("")
            continue
        if re.match(r"^Attribute\s+VB_Name", s, re.I) or re.match(r"^'\s*@", s):
            continue
        if re.match(r"^Option\s+Explicit", s, re.I) or re.match(r"^(?:Private|Public)\s+", s, re.I):
            break
        if s.startswith("'"):
            started = True
            doc_lines.append(s.lstrip("'").strip())
    return "\n".join(doc_lines).strip()


def check_vba_quality(code: str) -> dict:
    """檢查 VBA 程式碼有冇跟從 AGENTS.md 標準。"""
    has_option_explicit = bool(re.search(r"^\s*Option\s+Explicit\b", code, re.IGNORECASE | re.MULTILINE))
    has_error_handler = bool(re.search(r"On\s+Error\s+GoTo\s+\w+", code, re.IGNORECASE))
    uses_screen_off = bool(re.search(r"ScreenUpdating\s*=\s*False", code, re.IGNORECASE))
    restores_screen = bool(re.search(r"ScreenUpdating\s*=\s*(True|prev\w*)", code, re.IGNORECASE))
    has_select = bool(re.search(r"\.\s*(Select|Activate)\b", code, re.IGNORECASE))

    checks = [
        {"name": "Option Explicit", "ok": has_option_explicit, "hint": "強制宣告變數，避免拼錯字 bug"},
        {"name": "Error Handler", "ok": has_error_handler, "hint": "加上 On Error GoTo ErrHandler 防閃退"},
        {
            "name": "ScreenUpdating 還原",
            "ok": (not uses_screen_off) or restores_screen,
            "hint": "關咗畫面更新記得喺 CleanExit 還原",
        },
        {"name": "避免 Select / Activate", "ok": not has_select, "hint": "改用物件變數 (ws / rng) 更快更穩"},
    ]
    score = sum(1 for c in checks if c["ok"])
    return {"score": score, "total": len(checks), "checks": checks}


def extract_vba_io_spec(code: str, summary: str = "", stem: str = "") -> dict:
    """自動推斷 VBA 模組需要準備嘅工作表、檔案類型同預期輸出。"""
    src = code or ""
    sheets = []
    seen_s = set()
    for m in re.finditer(r'(?:Worksheets|Sheets)\s*\(\s*"([^"]+)"\s*\)', src, re.IGNORECASE):
        sh = m.group(1).strip()
        if sh and sh not in seen_s and not sh.upper().startswith("TMP_"):
            seen_s.add(sh)
            sheets.append(sh)

    uses_active = bool(re.search(r"\bActiveSheet\b", src, re.IGNORECASE))
    uses_folder_picker = "msoFileDialogFolderPicker" in src or "FileDialog" in src

    file_types = []
    for ext in (".xlsx", ".xlsm", ".xls", ".csv", ".pdf", ".docx", ".png"):
        if ext in src.lower():
            file_types.append(ext)

    if sheets:
        in_summary = f"工作表：{', '.join(sheets[:4])}"
    elif uses_folder_picker:
        in_summary = f"選擇資料夾（支援 {' / '.join(file_types[:3]) if file_types else 'Excel 檔'}）"
    elif uses_active:
        in_summary = "目前開啟嘅工作表 (ActiveSheet)"
    else:
        in_summary = "目前開啟嘅活頁簿 (ActiveWorkbook)"

    if ".png" in file_types:
        out_summary = "輸出 PNG 截圖（Screenshots\\ 資料夾）"
    elif ".pdf" in file_types:
        out_summary = "匯出 PDF 檔案至指定資料夾"
    elif "outlook" in src.lower():
        out_summary = "建立 Outlook 草稿（唔會誤發）"
    elif "saveas" in src.lower():
        out_summary = "另存新 Excel / 檔案"
    else:
        out_summary = "直接更新工作表或彈出結果視窗"

    spec = tool_specs.get_spec("vba", stem) if stem else None
    if spec:
        in_summary = tool_specs.summary(spec)

    return {
        "sheet_spec": spec,
        "input_sheets": sheets[:6],
        "file_types": file_types[:4],
        "input_summary": in_summary,
        "output_summary": out_summary,
    }


def list_vba_modules(category: str = "", q: str = "") -> list[dict]:
    if not VBA_STORE_DIR.exists():
        return []
    items = []
    q_low = q.strip().lower()
    for p in sorted(VBA_STORE_DIR.rglob("*.bas")):
        code = p.read_text(encoding="utf-8", errors="replace")
        fallback_cat = p.parent.name if p.parent != VBA_STORE_DIR else "cleaning"
        meta = _parse_header(code, p.stem, fallback_cat)
        mod_id = f"{p.parent.name}__{p.stem}"
        doc_path = VBA_DOCS_DIR / f"{p.stem}.md"
        quality = check_vba_quality(code)
        rel_path = p.resolve().relative_to(BASE_DIR.resolve()).as_posix()
        item = {
            "id": mod_id,
            "filename": p.name,
            "vb_name": meta["vb_name"],
            "title": meta["title"],
            "category": meta["category"],
            "category_label": VBA_CAT_LABELS.get(meta["category"], meta["category"]),
            "summary": meta["summary"],
            "tags": meta["tags"],
            "status": meta["status"],
            "updated": meta["updated"] or datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d"),
            "app": meta["app"],
            "macro": meta["macro"],
            "covers": meta["covers"],
            "path": rel_path,
            "line_count": len(code.splitlines()),
            "has_doc": doc_path.exists(),
            "quality_score": f"{quality['score']}/{quality['total']}",
            "io_spec": extract_vba_io_spec(code, meta["summary"], p.stem),
        }
        # "word" 唔係資料夾分類，而係按適用軟件篩選
        if category == "word":
            if item["app"].lower() != "word":
                continue
        elif category and category != "all" and item["category"] != category:
            continue
        if q_low:
            hay = " ".join(
                [item["title"], item["summary"], item["filename"], " ".join(item["tags"]), item["category"]]
            ).lower()
            if q_low not in hay:
                continue
        items.append(item)
    return items


def get_vba_module(mod_id: str) -> dict | None:
    if not VBA_STORE_DIR.exists():
        return None
    for p in VBA_STORE_DIR.rglob("*.bas"):
        cur_id = f"{p.parent.name}__{p.stem}"
        if cur_id == mod_id:
            code = p.read_text(encoding="utf-8", errors="replace")
            fallback_cat = p.parent.name if p.parent != VBA_STORE_DIR else "cleaning"
            meta = _parse_header(code, p.stem, fallback_cat)
            doc_path = VBA_DOCS_DIR / f"{p.stem}.md"
            doc_md = doc_path.read_text(encoding="utf-8", errors="replace") if doc_path.exists() else ""
            return {
                "id": cur_id,
                "filename": p.name,
                "file_path": p,
                "vb_name": meta["vb_name"],
                "title": meta["title"],
                "category": meta["category"],
                "category_label": VBA_CAT_LABELS.get(meta["category"], meta["category"]),
                "summary": meta["summary"],
                "tags": meta["tags"],
                "status": meta["status"],
                "updated": meta["updated"],
                "app": meta["app"],
                "macro": meta["macro"],
                "covers": meta["covers"],
                "private_consts": _extract_private_consts(code),
                "comment_doc": _extract_vba_comment_doc(code),
                "path": p.resolve().relative_to(BASE_DIR.resolve()).as_posix(),
                "code": code,
                "doc_md": doc_md,
                "quality": check_vba_quality(code),
                "io_spec": extract_vba_io_spec(code, meta["summary"], p.stem),
            }
    return None


def list_vba_suggestions() -> list[dict]:
    raw = read_json(VBA_SUGGEST_PATH, [])
    out = []
    for item in raw:
        out.append(
            {
                "id": item.get("id", ""),
                "title": item.get("title", ""),
                "topic": item.get("topic", ""),
                "category": item.get("category", "reconciliation"),
                "category_label": VBA_CAT_LABELS.get(item.get("category", ""), item.get("category", "")),
                "difficulty": item.get("difficulty", "中"),
                "time_saved": item.get("timeSaved", ""),
                "description": item.get("summary", ""),
                "prompt": item.get("prompt", ""),
                "app": item.get("app", "Excel"),
                "custom": bool(item.get("custom", False)),
                "status": item.get("status", "todo"),
                "linked_path": item.get("linked_path", ""),
                "kind": "vba",
            }
        )
    return out


def generate_vba_index_md() -> str:
    """產生精簡版 VBA 模組索引 Markdown（慳 Token 交接用）。"""
    mods = list_vba_modules()
    lines = [
        "# VBA 模組庫索引（自動同步）",
        "",
        f"共 **{len(mods)}** 個 `.bas` 模組（來源：`vba_store/store/`）",
        "",
        "| 分類 | 用喺 | 模組名稱 | 巨集 | 品質 | 檔案 |",
        "| --- | --- | --- | --- | --- | --- |",
    ]
    for m in mods:
        lines.append(
            f"| {m['category_label']} | {m.get('app', 'Excel')} | {m['title']} | `{m.get('macro', '-')}` | {m['quality_score']} | `{m['path']}` |"
        )
    return "\n".join(lines)


def render_vba_md(mod: dict) -> str:
    """將單一 VBA 模組分析成完整繁體中文（zh-hk）Markdown 說明文件。"""
    q = mod.get("quality") or {}
    io = mod.get("io_spec") or {}
    lines = [
        f"# {mod.get('title') or mod.get('filename')}",
        "",
        f"- **檔案路徑**：`{mod.get('path')}`",
        f"- **分類**：{mod.get('category_label', mod.get('category', ''))}",
        f"- **用喺**：{mod.get('app', 'Excel')}",
        f"- **巨集名稱 (`Public Sub`)**：`{mod.get('macro') or '-'}`",
    ]
    if mod.get("covers"):
        lines.append(f"- **對應建議 ID**：`{mod['covers']}`")
    if q:
        lines.append(f"- **品質檢查**：{q.get('score', 0)} / {q.get('total', 4)}")
    lines.append("")
    lines.append("## 用途說明")
    lines.append(mod.get("summary") or "（未填寫摘要）")
    lines.append("")
    lines.append("## 準備資料與輸出")
    lines.append(f"- **需要準備**：{io.get('input_summary', '目前工作表')}")
    lines.append(f"- **預期輸出**：{io.get('output_summary', '直接更新工作表')}")
    if io.get("sheet_spec"):
        lines.extend(["", tool_specs.to_markdown(io["sheet_spec"]).rstrip()])
    if mod.get("comment_doc"):
        lines.extend(["", "```text", mod["comment_doc"], "```"])
    lines.append("")
    if mod.get("private_consts"):
        lines.append("## 可以改嘅設定（模組頂部 `Private Const`）")
        lines.append("```vba")
        lines.extend(mod["private_consts"])
        lines.append("```")
        lines.append("")
    if q.get("checks"):
        lines.append("## 品質檢查明細")
        for ch in q["checks"]:
            mark = "✅" if ch["ok"] else "⚠️"
            lines.append(f"- {mark} **{ch['name']}** — {ch['hint']}")
        lines.append("")
    lines.append("## 匯入與執行方法")
    lines.append(f"1. 喺 {mod.get('app', 'Excel')} 按 `Alt + F11` 開啟 VBA 編輯器。")
    lines.append(f"2. 右鍵專案 → `Import File...` → 揀選 `{mod.get('filename')}`。")
    lines.append(f"3. 返去按 `Alt + F8` 執行 `{mod.get('macro') or mod.get('vb_name')}`。")
    lines.append("")
    return "\n".join(lines)
