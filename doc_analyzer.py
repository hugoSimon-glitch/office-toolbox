"""
Office Toolbox Python 腳本自動分析器（純本地 AST，免 API 費）
自動檢查 Python 檔案在做甚麼，並產生繁體中文（zh-hk）Markdown 說明文件。
"""
import ast
import re
import sys
from datetime import datetime
from pathlib import Path

import tool_specs
from json_store import read_json

BASE_DIR = Path(__file__).resolve().parent
STDLIB_NAMES = set(getattr(sys, "stdlib_module_names", ()))

PACKAGE_HINTS = {
    "pandas": "表格數據處理、Excel/CSV 合併、分組與對數",
    "openpyxl": "讀寫與格式化 Excel (.xlsx) 工作簿",
    "numpy": "數值運算與陣列計算",
    "pdfplumber": "提取 PDF 表格與文字",
    "pypdf": "讀取、合併或分拆 PDF 檔案",
    "PyPDF2": "讀取、合併或分拆 PDF 檔案",
    "docx": "讀寫 Word (.docx) 報表",
    "requests": "發送 HTTP 請求 / 串接外部 API",
    "bs4": "解析 HTML / 網頁資料",
    "sqlite3": "本地 SQLite 資料庫讀寫",
    "csv": "讀寫 CSV 純文字表格",
    "json": "讀寫 JSON 設定或資料檔",
    "os": "存取作業系統環境變數與檔案操作",
    "sys": "系統參數與結束狀態碼控制",
    "shutil": "複製、搬移或整理檔案與資料夾",
    "pathlib": "安全處理檔案路徑",
    "argparse": "解析命令列參數（CLI flags）",
    "datetime": "日期、月份與時間計算",
    "re": "正則表達式文字匹配與提取",
    "smtplib": "發送電郵通知",
    "email": "組裝電郵內容與附件",
    "flask": "本地網頁伺服器與 API",
}

CAT_LABELS = {
    "excel": "📊 Excel / 對數",
    "invoice_pdf": "🧾 發票 / PDF",
    "tax_finance": "💰 稅務 / 財務",
    "word": "📝 Word / 文件",
    "web": "🌐 網頁 / 爬蟲",
    "database": "🗄️ 資料庫 / SQL",
    "automation": "⚙️ 自動歸檔 / 提醒",
}


def _extract_attr_name(node) -> str:
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        parent = _extract_attr_name(node.value)
        return f"{parent}.{node.attr}" if parent else node.attr
    return ""


def _const_str(node) -> str:
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    return ""


def analyze_python_file(script_path: Path, meta: dict | None = None, base_dir: Path | None = None) -> dict:
    """用 AST 靜態分析單一 Python 檔案，回傳結構化分析結果。"""
    base_dir = base_dir or BASE_DIR
    source = script_path.read_text(encoding="utf-8", errors="replace")
    lines = source.splitlines()
    try:
        rel_path = script_path.resolve().relative_to(base_dir.resolve()).as_posix()
    except ValueError:
        rel_path = script_path.name

    info = {
        "name": script_path.name,
        "path": rel_path,
        "title": (meta or {}).get("title") or script_path.stem.replace("_", " "),
        "category": (meta or {}).get("category", ""),
        "category_label": CAT_LABELS.get((meta or {}).get("category", ""), (meta or {}).get("category", "未分類")),
        "registry_desc": (meta or {}).get("description", ""),
        "line_count": len(lines),
        "size_bytes": script_path.stat().st_size if script_path.exists() else len(source.encode("utf-8")),
        "mtime": datetime.fromtimestamp(script_path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
        if script_path.exists()
        else datetime.now().strftime("%Y-%m-%d %H:%M"),
        "syntax_ok": True,
        "syntax_error": "",
        "docstring": "",
        "imports_stdlib": [],
        "imports_third_party": [],
        "functions": [],
        "classes": [],
        "cli_args": [],
        "io_inputs": [],
        "io_outputs": [],
        "warnings": [],
        "has_main_guard": False,
        "inferred_actions": [],
    }

    try:
        tree = ast.parse(source, filename=str(script_path))
    except SyntaxError as e:
        info["syntax_ok"] = False
        info["syntax_error"] = f"第 {e.lineno} 行語法錯誤：{e.msg}"
        info["warnings"].append(f"語法錯誤，無法完整解析（第 {e.lineno} 行：{e.msg}）。")
        return info

    info["docstring"] = (ast.get_docstring(tree) or "").strip()

    seen_imports = set()
    read_hits = set()
    write_hits = set()
    warn_hits = set()
    cli_args = []

    for node in ast.walk(tree):
        # Imports
        if isinstance(node, ast.Import):
            for alias in node.names:
                root_pkg = alias.name.split(".")[0]
                seen_imports.add(root_pkg)
        elif isinstance(node, ast.ImportFrom) and node.module:
            root_pkg = node.module.split(".")[0]
            seen_imports.add(root_pkg)

        # Functions (top-level handled below for order; here just check calls)
        if isinstance(node, ast.Call):
            fn = _extract_attr_name(node.func)
            low = fn.lower()

            # Read/Input detection
            if any(k in low for k in ("read_excel", "read_csv", "read_json", "load_workbook", "pdfplumber.open")):
                read_hits.add(f"`{fn}()` 讀取資料檔")
            if fn == "open":
                mode = ""
                if len(node.args) >= 2:
                    mode = _const_str(node.args[1])
                for kw in node.keywords:
                    if kw.arg == "mode":
                        mode = _const_str(kw.value)
                if any(m in mode for m in ("w", "a", "x")):
                    write_hits.add("`open(..., mode='w/a')` 寫入文字/檔案")
                else:
                    read_hits.add("`open()` 讀取檔案")

            # Write/Output detection
            if any(k in low for k in ("to_excel", "to_csv", "to_json", "excelwriter", "write_text", "write_bytes")):
                write_hits.add(f"`{fn}()` 輸出報表或檔案")
            if "shutil.copy" in low:
                write_hits.add(f"`{fn}()` 複製檔案")
            if "shutil.move" in low:
                write_hits.add(f"`{fn}()` 搬移檔案")
                warn_hits.add("會實際搬移檔案（`shutil.move`），執行前建議確認目標路徑。")
            if any(k in low for k in ("os.remove", "os.unlink", "shutil.rmtree", ".unlink")):
                warn_hits.add(f"包含刪除檔案/資料夾操作（`{fn}`），請小心使用。")
            if fn == "input":
                warn_hits.add("使用咗 `input()` 等待鍵盤輸入，喺網頁執行時可能會逾時，建議改用 `argparse` 參數。")
            if any(k in low for k in ("requests.get", "requests.post", "urllib.request")):
                warn_hits.add("會連線外部網絡（HTTP 請求）。")
            if any(k in low for k in ("subprocess.run", "os.system")):
                warn_hits.add(f"會呼叫外部系統指令（`{fn}`）。")
            if fn.endswith("add_argument") and node.args:
                flag = _const_str(node.args[0])
                if flag:
                    default_val = ""
                    help_txt = ""
                    for kw in node.keywords:
                        if kw.arg == "default" and isinstance(kw.value, ast.Constant):
                            default_val = str(kw.value.value)
                        if kw.arg == "help":
                            help_txt = _const_str(kw.value)
                    cli_args.append({"flag": flag, "default": default_val, "help": help_txt})

    # Environment variable clues
    if "PYSTORE_DATA_IN" in source:
        read_hits.add("環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）")
    if "PYSTORE_DATA_OUT" in source:
        write_hits.add("環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）")

    # Classify imports
    for pkg in sorted(seen_imports):
        if pkg in STDLIB_NAMES:
            info["imports_stdlib"].append(pkg)
        else:
            info["imports_third_party"].append(pkg)

    # Top-level structure + main guard
    for node in tree.body:
        if isinstance(node, ast.FunctionDef):
            args_list = [a.arg for a in node.args.args]
            doc = (ast.get_docstring(node) or "").strip().splitlines()
            info["functions"].append(
                {
                    "name": node.name,
                    "args": args_list,
                    "lineno": node.lineno,
                    "doc": doc[0] if doc else "",
                }
            )
        elif isinstance(node, ast.ClassDef):
            doc = (ast.get_docstring(node) or "").strip().splitlines()
            methods = [n.name for n in node.body if isinstance(n, ast.FunctionDef)]
            info["classes"].append(
                {
                    "name": node.name,
                    "methods": methods,
                    "lineno": node.lineno,
                    "doc": doc[0] if doc else "",
                }
            )
        elif isinstance(node, ast.If):
            test_src = ast.unparse(node.test) if hasattr(ast, "unparse") else ""
            if "__name__" in test_src and "__main__" in test_src:
                info["has_main_guard"] = True

    info["cli_args"] = cli_args
    info["io_inputs"] = sorted(read_hits)
    info["io_outputs"] = sorted(write_hits)
    info["warnings"] = sorted(warn_hits)
    if not info["has_main_guard"] and info["functions"]:
        info["warnings"].append("未見到 `if __name__ == '__main__':` 入口保護，被其他腳本 import 時可能會自動執行。")

    # Infer high-level plain zh-hk actions
    actions = []
    if info["io_inputs"]:
        actions.append("讀取外部檔案或 `data_in/` 資料")
    if "pandas" in seen_imports:
        actions.append("用 pandas 進行表格整理、篩選或計算")
    if "openpyxl" in seen_imports or any("excel" in x.lower() for x in write_hits):
        actions.append("產生 / 匯出 Excel (.xlsx) 報表")
    if any("pdf" in p.lower() for p in seen_imports):
        actions.append("處理 PDF 單據或月結單")
    if any("shutil.copy" in x for x in write_hits):
        actions.append("複製 / 歸檔檔案")
    if any("shutil.move" in x for x in write_hits):
        actions.append("搬移 / 重新整理檔案")
    if not actions:
        actions.append("執行本地計算或邏輯處理並輸出文字結果")
    info["inferred_actions"] = actions
    return info


def render_script_md(info: dict, include_title_heading: bool = True) -> str:
    """將單一腳本嘅分析結果轉成繁體中文 Markdown。"""
    lines = []
    if include_title_heading:
        lines.append(f"# {info['title']}")
        lines.append("")

    lines.append(f"- **檔案路徑**：`{info['path']}`")
    if info.get("category_label"):
        lines.append(f"- **分類**：{info['category_label']}")
    lines.append(f"- **規模**：{info['line_count']} 行 · {info['size_bytes']} bytes · 更新時間 `{info['mtime']}`")
    status_txt = "✅ 語法正常" if info["syntax_ok"] else f"❌ {info['syntax_error']}"
    lines.append(f"- **狀態**：{status_txt}")
    lines.append("")

    lines.append("## 呢個 Python 做緊咩？")
    if info.get("registry_desc"):
        lines.append(info["registry_desc"])
    if info.get("docstring") and info["docstring"] != info.get("registry_desc"):
        lines.append("")
        lines.append("> **程式碼內註解（Docstring）**：")
        for dl in info["docstring"].splitlines():
            lines.append(f"> {dl}")
    if not info.get("registry_desc") and not info.get("docstring"):
        lines.append("（呢份腳本未填寫說明，以下係系統根據程式碼自動推斷嘅用途：）")
    lines.append("")
    lines.append("**自動推斷主要動作**：")
    for act in info["inferred_actions"]:
        lines.append(f"- {act}")
    lines.append("")

    spec = tool_specs.get_spec("py", Path(info["path"]).stem) if info["path"].startswith("store/") else None
    if spec:
        lines.append(tool_specs.to_markdown(spec))

    lines.append("## 輸入與輸出")
    if info["io_inputs"]:
        lines.append("**讀取 / 輸入來源**：")
        for x in info["io_inputs"]:
            lines.append(f"- {x}")
    else:
        lines.append("- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）")
    if info["io_outputs"]:
        lines.append("**寫入 / 輸出結果**：")
        for x in info["io_outputs"]:
            lines.append(f"- {x}")
    else:
        lines.append("- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果")
    lines.append("")

    lines.append("## 使用套件")
    if info["imports_third_party"]:
        lines.append("**第三方套件（需 pip 安裝）**：")
        for pkg in info["imports_third_party"]:
            hint = PACKAGE_HINTS.get(pkg, "第三方功能套件")
            lines.append(f"- `{pkg}` — {hint}")
    else:
        lines.append("- **第三方套件**：無（純標準庫，免安裝）")
    if info["imports_stdlib"]:
        std_list = ", ".join(f"`{p}`" for p in info["imports_stdlib"])
        lines.append(f"- **Python 標準庫**：{std_list}")
    lines.append("")

    if info["cli_args"]:
        lines.append("## 可用參數（CLI Arguments）")
        lines.append("| 參數 | 預設值 | 說明 |")
        lines.append("| --- | --- | --- |")
        for a in info["cli_args"]:
            lines.append(f"| `{a['flag']}` | `{a['default'] or '-'}` | {a['help'] or '-'} |")
        lines.append("")

    if info["functions"] or info["classes"]:
        lines.append("## 程式結構")
        for c in info["classes"]:
            methods = ", ".join(f"`{m}()`" for m in c["methods"]) or "無"
            lines.append(f"- 類別 `class {c['name']}`（第 {c['lineno']} 行）— 方法：{methods}")
        for f in info["functions"]:
            args_str = ", ".join(f["args"])
            doc_str = f" — {f['doc']}" if f["doc"] else ""
            lines.append(f"- 函式 `def {f['name']}({args_str})`（第 {f['lineno']} 行）{doc_str}")
        lines.append("")

    if info["warnings"]:
        lines.append("## 自動檢查注意點")
        for w in info["warnings"]:
            lines.append(f"- ⚠️ {w}")
        lines.append("")

    lines.append("## 執行方式")
    lines.append("```powershell")
    if info["cli_args"]:
        sample_flags = " ".join(f"{a['flag']} <值>" for a in info["cli_args"][:2])
        lines.append(f"python {info['path']} {sample_flags}")
    else:
        lines.append(f"python {info['path']}")
    lines.append("```")
    lines.append("")
    return "\n".join(lines)


def generate_store_docs(base_dir: Path | None = None, write_files: bool = True) -> dict:
    """掃描 Store 工具庫所有 Python 腳本，產生中文總覽 store/DOCS.md 及各腳本獨立 .md。"""
    base_dir = base_dir or BASE_DIR
    store_dir = base_dir / "store"
    registry_path = store_dir / "registry.json"
    docs_dir = store_dir / "docs"
    data_out_dir = base_dir / "workspace" / "data_out"

    registry = read_json(registry_path, [])
    meta_by_path = {item.get("path", "").replace("\\", "/"): item for item in registry}

    scripts = sorted(store_dir.rglob("*.py"))
    results = []
    per_script_files = []

    if write_files:
        docs_dir.mkdir(parents=True, exist_ok=True)
        data_out_dir.mkdir(parents=True, exist_ok=True)

    for sp in scripts:
        rel = sp.resolve().relative_to(base_dir.resolve()).as_posix()
        meta = meta_by_path.get(rel)
        info = analyze_python_file(sp, meta=meta, base_dir=base_dir)
        md = render_script_md(info)
        info["markdown"] = md
        results.append(info)
        if write_files:
            md_name = f"{sp.parent.name}__{sp.stem}.md"
            (docs_dir / md_name).write_text(md, encoding="utf-8")
            per_script_files.append(f"store/docs/{md_name}")

    # Build combined store/DOCS.md
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    ok_count = sum(1 for r in results if r["syntax_ok"])
    warn_count = sum(len(r["warnings"]) for r in results)

    summary_lines = [
        "# Office Toolbox — 工具庫自動說明文件（中文版）",
        "",
        f"> 自動產生時間：`{now_str}` · 共掃描 **{len(results)}** 個 Python 工具 · 語法正常 **{ok_count}/{len(results)}** · 檢查提示 **{warn_count}** 項",
        "",
        "## 工具總覽表",
        "",
        "| 分類 | 工具名稱 | 檔案 | 行數 | 第三方套件 | 狀態 |",
        "| --- | --- | --- | ---: | --- | --- |",
    ]
    for r in results:
        pkgs = ", ".join(r["imports_third_party"]) if r["imports_third_party"] else "標準庫"
        status = "✅ 正常" if r["syntax_ok"] else "❌ 語法錯誤"
        summary_lines.append(
            f"| {r['category_label']} | {r['title']} | `{r['path']}` | {r['line_count']} | {pkgs} | {status} |"
        )

    summary_lines.append("")
    summary_lines.append("---")
    summary_lines.append("")
    for r in results:
        summary_lines.append(f"## {r['title']}")
        summary_lines.append("")
        summary_lines.append(render_script_md(r, include_title_heading=False))
        summary_lines.append("---")
        summary_lines.append("")

    full_md = "\n".join(summary_lines)
    if write_files:
        (store_dir / "DOCS.md").write_text(full_md, encoding="utf-8")
        (data_out_dir / "STORE_DOCS.md").write_text(full_md, encoding="utf-8")

    return {
        "ok": True,
        "generated_at": now_str,
        "count": len(results),
        "ok_count": ok_count,
        "warning_count": warn_count,
        "doc_path": "store/DOCS.md",
        "export_path": "workspace/data_out/STORE_DOCS.md",
        "per_script_files": per_script_files,
        "markdown": full_md,
        "scripts": [
            {
                "name": r["name"],
                "title": r["title"],
                "path": r["path"],
                "syntax_ok": r["syntax_ok"],
                "warnings": r["warnings"],
            }
            for r in results
        ],
    }


def extract_py_io_spec(code: str, meta: dict | None = None) -> dict:
    """自動推斷 Python 腳本需要放入 data_in 嘅檔案類型 / 建議檔名及預期輸出檔名。"""
    meta = meta or {}
    params = meta.get("params") or []
    input_names = []
    output_names = []
    seen_in = set()
    seen_out = set()

    # 1. Explicit hints from registry.json params
    for p in params:
        lbl = (p.get("label") or "").lower()
        ph = (p.get("placeholder") or "").strip()
        dv = (p.get("default") or "").strip()
        if "輸出" in lbl or "output" in (p.get("name") or "").lower():
            cand = dv or ph
            if cand and "." in cand and cand not in seen_out:
                seen_out.add(cand)
                output_names.append(cand)
        elif "data_in" in lbl or "檔名" in lbl or "file" in (p.get("name") or "").lower():
            cand = ph or dv
            if cand and "." in cand and cand not in seen_in:
                seen_in.add(cand)
                input_names.append(cand)

    # 2. Scan code for file extensions / glob patterns
    code_str = code or ""
    exts = []
    for ext in (".xlsx", ".xls", ".csv", ".pdf", ".docx", ".doc", ".json", ".db", ".txt"):
        if ext in code_str.lower():
            exts.append(ext)

    # 3. Scan literal output filenames near DATA_OUT / out_path
    for m in re.finditer(r'(?:DATA_OUT|out_dir)\s*/\s*["\']([A-Za-z0-9_\-\.]+\.(?:xlsx|csv|pdf|docx|txt|md|json|db))["\']', code_str):
        fn = m.group(1)
        if fn not in seen_out:
            seen_out.add(fn)
            output_names.append(fn)

    # 4. Scan literal input filenames near DATA_IN / in_dir
    for m in re.finditer(r'(?:DATA_IN|in_dir)\s*/\s*["\']([A-Za-z0-9_\-\.]+\.(?:xlsx|csv|pdf|docx|txt|md|json|db))["\']', code_str):
        fn = m.group(1)
        if fn not in seen_in:
            seen_in.add(fn)
            input_names.append(fn)

    needs_data_in = ("PYSTORE_DATA_IN" in code_str) or ("data_in" in code_str.lower()) or bool(input_names)
    if input_names:
        summary = " / ".join(input_names)
    elif needs_data_in and exts:
        summary = f"任意 {' / '.join(exts[:3])} 檔案（放於 data_in）"
    elif needs_data_in:
        summary = "放入 workspace/data_in/"
    else:
        summary = "無須輸入檔（直接填參數）"

    rel = str(meta.get("path", "")).replace("\\", "/")
    spec = tool_specs.get_spec("py", Path(rel).stem) if rel.startswith("store/") else None
    if spec:
        summary = tool_specs.summary(spec)

    return {
        "sheet_spec": spec,
        "needs_file": needs_data_in,
        "input_files": input_names,
        "file_types": exts[:4],
        "input_summary": summary,
        "output_files": output_names,
        "output_summary": " / ".join(output_names) if output_names else "螢幕文字輸出（或自動產生於 data_out）",
    }


def extract_py_params(code: str, existing_params: list | None = None) -> list[dict]:
    """如果 registry.json 未填 params，自動用 AST 抽取 argparse 參數（如 --url, --list, --file）。"""
    if existing_params:
        return existing_params
    try:
        tree = ast.parse(code or "")
    except SyntaxError:
        return []

    params = []
    seen = set()
    for node in ast.walk(tree):
        if not isinstance(node, ast.Call):
            continue
        fn = _extract_attr_name(node.func)
        if not fn.endswith("add_argument") or not node.args:
            continue

        # Find the long flag (prefer --xxx)
        flags = [_const_str(a) for a in node.args if _const_str(a).startswith("-")]
        if not flags:
            continue
        flag = next((fl for fl in flags if fl.startswith("--")), flags[0])
        if flag in seen or flag in ("-h", "--help"):
            continue
        seen.add(flag)

        name = flag.lstrip("-").replace("-", "_")
        default_val = ""
        help_txt = ""
        is_bool = False
        for kw in node.keywords:
            if kw.arg == "default" and isinstance(kw.value, ast.Constant):
                if kw.value.value is not None:
                    default_val = str(kw.value.value)
            elif kw.arg == "help":
                help_txt = _const_str(kw.value)
            elif kw.arg == "action" and _const_str(kw.value) in ("store_true", "store_false"):
                is_bool = True

        params.append(
            {
                "name": name,
                "flag": flag,
                "label": f"{flag} {('— ' + help_txt) if help_txt else ''}".strip(),
                "default": "" if is_bool else default_val,
                "placeholder": "填 1/true 啟用（留空略過）" if is_bool else (default_val or f"輸入 {flag} 嘅值"),
                "is_bool": is_bool,
            }
        )
    return params
