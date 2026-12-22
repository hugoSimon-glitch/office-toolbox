"""
批量匯入程式碼解析器（Batch Import Parser）
支援直接貼上 Claude / AI 輸出嘅 Markdown（含多個 ```python / ```vba 區塊），
或者同時上傳多個 .md / .txt / .py / .bas 檔案。
自動識別語言、檔名、標題、分類同標籤（重用 auto_namer.py）。
"""
import re
from pathlib import Path

from auto_namer import detect_kind_and_suggest

FENCE_RE = re.compile(r"```([a-zA-Z0-9_+-]*)\s*\r?\n(.*?)```", re.DOTALL)
FILENAME_HINT_RE = re.compile(
    r"(?:`|\*\*|###\s+|##\s+|#\s*File:\s*|檔案[：:]\s*|File[：:]\s*)([A-Za-z0-9_\-\u4e00-\u9fff]+\.(?:py|bas))",
    re.IGNORECASE,
)
VB_NAME_RE = re.compile(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"', re.IGNORECASE | re.MULTILINE)


def _detect_kind(lang: str, code: str, hint_name: str = "") -> str | None:
    l = (lang or "").strip().lower()
    if l in ("py", "python", "python3"):
        return "py"
    if l in ("vba", "vb", "vbscript", "bas", "excel-vba"):
        return "vba"
    if hint_name.lower().endswith(".py"):
        return "py"
    if hint_name.lower().endswith(".bas"):
        return "vba"
    # Unlabelled block heuristics
    if l == "" and len(code.splitlines()) >= 4:
        if re.search(r"^\s*(Option\s+Explicit|Attribute\s+VB_Name|(?:Public|Private)\s+Sub\s+\w+|Sub\s+\w+\()", code, re.I | re.M):
            return "vba"
        if re.search(r"^\s*(import\s+\w+|from\s+\w+\s+import|def\s+\w+\(|class\s+\w+)", code, re.M):
            return "py"
    return None


def _extract_hint_filename(text_before: str, code: str, kind: str) -> str:
    # 1. VBA Attribute VB_Name inside code
    if kind == "vba":
        m_vb = VB_NAME_RE.search(code)
        if m_vb:
            name = m_vb.group(1).strip()
            return name if name.lower().endswith(".bas") else f"{name}.bas"

    # 2. Look at the last 3 non-empty lines before the code block
    tail_lines = [ln.strip() for ln in (text_before or "").splitlines() if ln.strip()][-3:]
    for ln in reversed(tail_lines):
        m = FILENAME_HINT_RE.search(ln)
        if m:
            fn = m.group(1).strip()
            if (kind == "py" and fn.lower().endswith(".py")) or (kind == "vba" and fn.lower().endswith(".bas")):
                return fn
        # Also catch bare filename like "my_script.py"
        m2 = re.search(r"\b([A-Za-z0-9_\-]+\.(?:py|bas))\b", ln)
        if m2:
            fn = m2.group(1).strip()
            if (kind == "py" and fn.lower().endswith(".py")) or (kind == "vba" and fn.lower().endswith(".bas")):
                return fn
    return ""


def parse_markdown_batch(markdown_text: str) -> list[dict]:
    """從一段 Markdown 文字解析出所有 Python 與 VBA 程式碼區塊。"""
    items = []
    if not markdown_text or not markdown_text.strip():
        return items

    for idx, match in enumerate(FENCE_RE.finditer(markdown_text), start=1):
        lang = match.group(1) or ""
        code = match.group(2).strip("\r\n")
        if len(code.strip()) < 10:
            continue

        start_pos = match.start()
        before = markdown_text[max(0, start_pos - 400) : start_pos]
        kind = _detect_kind(lang, code)
        if not kind:
            continue

        hint_name = _extract_hint_filename(before, code, kind)
        sug = detect_kind_and_suggest(code, current_name=hint_name, kind=kind)
        final_name = hint_name or sug["filename"]
        # Ensure right extension
        if kind == "py" and not final_name.lower().endswith(".py"):
            final_name += ".py"
        if kind == "vba" and not final_name.lower().endswith(".bas"):
            final_name += ".bas"

        items.append(
            {
                "id": f"blk_{idx}",
                "kind": kind,
                "filename": final_name,
                "title": sug["title"],
                "category": sug["category"],
                "tags": sug.get("tags", []),
                "target": "store" if kind == "vba" else "draft",
                "line_count": len(code.splitlines()),
                "code": code,
                "source": "markdown",
                "reason": ("偵測到標註檔名" if hint_name else sug.get("reason", "")),
            }
        )
    return items


def parse_uploaded_file(filename: str, content: str) -> list[dict]:
    """根據上傳檔案副檔名解析成單一或多個匯入項目。"""
    ext = Path(filename).suffix.lower()
    if ext in (".md", ".markdown", ".txt"):
        items = parse_markdown_batch(content)
        # If .txt looks like raw code with no fences, fall back cleanly
        if not items and content.strip():
            kind = _detect_kind("", content, filename)
            if kind:
                sug = detect_kind_and_suggest(content, current_name=filename, kind=kind)
                items.append(
                    {
                        "id": f"file_{Path(filename).stem}",
                        "kind": kind,
                        "filename": sug["filename"],
                        "title": sug["title"],
                        "category": sug["category"],
                        "tags": sug.get("tags", []),
                        "target": "store" if kind == "vba" else "draft",
                        "line_count": len(content.splitlines()),
                        "code": content.strip("\r\n"),
                        "source": filename,
                        "reason": sug.get("reason", ""),
                    }
                )
        else:
            for it in items:
                it["source"] = filename
        return items

    if ext in (".py", ".bas"):
        kind = "py" if ext == ".py" else "vba"
        sug = detect_kind_and_suggest(content, current_name=filename, kind=kind)
        return [
            {
                "id": f"file_{Path(filename).stem}",
                "kind": kind,
                "filename": Path(filename).name,
                "title": sug["title"],
                "category": sug["category"],
                "tags": sug.get("tags", []),
                "target": "store",
                "line_count": len(content.splitlines()),
                "code": content.strip("\r\n"),
                "source": filename,
                "reason": "直接匯入原始碼檔案",
            }
        ]
    return []


def _tokenize(text: str) -> set[str]:
    """抽取中英文詞彙作本地相似度匹配（免 API 費）。"""
    s = (text or "").lower()
    en_tokens = set(re.findall(r"[a-z0-9]{2,}", s))
    # Stopwords that cause false positives
    stop = {
        "py", "bas", "mod", "the", "and", "for", "with", "from", "import", "def", "sub",
        "end", "dim", "set", "csv", "xlsx", "excel", "word", "vba", "python", "data",
        "file", "tool", "auto", "script", "new", "test", "draft", "json", "txt",
    }
    en_tokens -= stop
    # 2-char CJK bigrams for Chinese title matching
    zh_chunks = re.findall(r"[\u4e00-\u9fff]{2,}", s)
    zh_bigrams = set()
    for ch in zh_chunks:
        if len(ch) == 2:
            zh_bigrams.add(ch)
        else:
            for i in range(len(ch) - 1):
                zh_bigrams.add(ch[i : i + 2])
    return en_tokens | zh_bigrams


def attach_idea_matches(items: list[dict], py_ideas: list[dict], vba_ideas: list[dict]) -> list[dict]:
    """幫每個待匯入項目自動配對最相關嘅建議 ID（優先精準 ID 匹配，其次詞彙重疊）。"""
    for it in items:
        pool = vba_ideas if it.get("kind") == "vba" else py_ideas
        hay_id = " ".join([it.get("filename", ""), it.get("title", ""), it.get("code", "")[:600], it.get("source", "")]).lower()
        item_tokens = _tokenize(" ".join([it.get("filename", ""), it.get("title", ""), " ".join(it.get("tags", []))]))
        code_tokens = _tokenize(it.get("code", "")[:800])

        best_idea = None
        best_score = 0

        for idea in pool:
            if idea.get("status") == "done":
                continue
            iid = (idea.get("id") or "").lower()
            if not iid:
                continue

            score = 0
            # 1. Exact idea ID mentioned in filename, header, or code!
            if iid in hay_id:
                score += 100

            # 2. Title + summary keyword overlap
            idea_tokens = _tokenize(" ".join([idea.get("title", ""), idea.get("description") or idea.get("summary") or ""]))
            overlap_main = len(item_tokens & idea_tokens)
            overlap_code = len(code_tokens & idea_tokens)
            score += overlap_main * 5 + min(overlap_code, 6) * 2

            if score > best_score:
                best_score = score
                best_idea = idea

        if best_idea and best_score >= 8:
            it["matched_idea_id"] = best_idea.get("id", "")
            it["matched_idea_title"] = best_idea.get("title", "")
            it["match_score"] = best_score
        else:
            it["matched_idea_id"] = ""
            it["matched_idea_title"] = ""
            it["match_score"] = 0
    return items
