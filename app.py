import ast
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path
from urllib.parse import quote, urlsplit

from flask import Flask, Response, jsonify, render_template, request, send_from_directory
from werkzeug.utils import secure_filename

from doc_analyzer import (
    analyze_python_file,
    extract_py_io_spec,
    extract_py_params,
    generate_store_docs,
    render_script_md,
)
from auto_namer import detect_kind_and_suggest
from backup_manager import BackupError, build_backup, restore_backup
from batch_importer import attach_idea_matches, parse_markdown_batch, parse_uploaded_file
from data_masker import mask_table_file
from formula_analyzer import analyze_formula, autofix_formula, list_formula_templates
from input_checker import Checker, build_samples, has_sample, required_flags, usable_map, zip_samples
from json_store import JsonDataError, read_json, write_json
import project_manager as projects
import uat_dashboard
import workflow_engine as flows
from tool_specs import get_spec
from vba_manager import (
    VBA_CATEGORIES,
    add_vba_category,
    delete_vba_category,
    reload_vba_categories,
    VBA_DOCS_DIR,
    VBA_ROOT,
    VBA_STORE_DIR,
    VBA_SUGGEST_PATH,
    check_vba_quality,
    generate_vba_index_md,
    get_vba_module,
    list_vba_modules,
    list_vba_suggestions,
    render_vba_md,
)

VBA_DRAFTS_DIR = VBA_ROOT / "workspace"
VBA_DRAFTS_DIR.mkdir(parents=True, exist_ok=True)

BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"
FAVORITES_PATH = BASE_DIR / "favorites.json"
PRESETS_PATH = BASE_DIR / "workspace" / "param_presets.json"


def load_config():
    default = {
        "app_name": "Office Toolbox — Excel・Word・PDF 私人工具庫",
        "host": "127.0.0.1",
        "port": 5050,
        "data_in_dir": "workspace/data_in",
        "data_out_dir": "workspace/data_out",
        "drafts_dir": "workspace/drafts",
        "store_dir": "store",
        "suggest_dir": "suggest",
        "timeout_seconds": 60,
        "auto_reload": False,
    }
    try:
        default.update(read_json(CONFIG_PATH, {}))
    except JsonDataError as e:
        raise SystemExit(f"[錯誤] {e}")
    return default


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(errors="replace")  # 繁中 Windows（cp950）印唔到部分廣東話字，唔好因此開唔到
CONFIG = load_config()
STORE_DIR = BASE_DIR / CONFIG["store_dir"]
REGISTRY_PATH = STORE_DIR / "registry.json"
DRAFTS_DIR = BASE_DIR / CONFIG["drafts_dir"]
DATA_IN_DIR = BASE_DIR / CONFIG["data_in_dir"]
DATA_OUT_DIR = BASE_DIR / CONFIG["data_out_dir"]
ACTIVE_PROJECT = projects.DEFAULT_ID
if projects.load_error():  # 清單損壞都要開到工具箱；介面會顯示警告，亦唔會覆寫個檔
    print(f"[警告] {projects.load_error()}\n[警告] 暫時用「預設」項目。")
elif projects.get_project(CONFIG.get("active_project", "")) and CONFIG["active_project"] != projects.DEFAULT_ID:
    ACTIVE_PROJECT = CONFIG["active_project"]
    DATA_IN_DIR, DATA_OUT_DIR = projects.project_dirs(ACTIVE_PROJECT)
SUGGEST_DIR = BASE_DIR / CONFIG["suggest_dir"]
IDEAS_PATH = SUGGEST_DIR / "ideas.json"
PROMPTS_PATH = SUGGEST_DIR / "prompts.json"
HISTORY_PATH = BASE_DIR / "workspace" / "run_history.json"

CATEGORIES = [
    {"id": "excel", "label": "Excel / 對數", "icon": "📊"},
    {"id": "invoice_pdf", "label": "發票 / PDF", "icon": "🧾"},
    {"id": "tax_finance", "label": "稅務 / 財務", "icon": "💰"},
    {"id": "word", "label": "Word / 文件", "icon": "📝"},
    {"id": "web", "label": "網頁 / 爬蟲", "icon": "🌐"},
    {"id": "database", "label": "資料庫 / SQL", "icon": "🗄️"},
    {"id": "automation", "label": "自動歸檔 / 提醒", "icon": "⚙️"},
]
CATEGORY_IDS = {c["id"] for c in CATEGORIES}

for d in (
    STORE_DIR,
    DRAFTS_DIR,
    DATA_IN_DIR,
    DATA_OUT_DIR,
    SUGGEST_DIR,
    *[STORE_DIR / c["id"] for c in CATEGORIES],
):
    d.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB upload limit
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.config["SEND_FILE_MAX_AGE_DEFAULT"] = 0

LOCAL_HOSTS = {"127.0.0.1", "localhost", "::1"}


@app.before_request
def block_foreign_requests():
    """只接受本機頁面發出嘅請求，防止其他網站經瀏覽器操作工具庫（CSRF / DNS rebinding）。"""
    try:
        host = urlsplit(f"//{request.host}").hostname
    except ValueError:
        host = None
    if host not in LOCAL_HOSTS:
        return jsonify({"ok": False, "error": "只接受本機連線"}), 403
    if request.path.startswith("/api/"):
        origin = request.headers.get("Origin")
        foreign_origin = origin is not None and origin != f"{request.scheme}://{request.host}"
        if foreign_origin or request.headers.get("Sec-Fetch-Site") in ("cross-site", "same-site"):
            return jsonify({"ok": False, "error": "已擋住來自其他網站嘅請求"}), 403
    return None


# 會寫入或者刪除輸出夾檔案嘅功能：工作流靠比較輸出夾搵每步嘅結果，執行期間要停用
TOUCH_OUTPUTS = {
    "api_draft_run", "api_clear_data_out", "api_files_delete", "api_mask_file", "api_docs_single_tool", "api_docs_single_vba", "api_docs_hub_manual",
    "api_docs_generate",
}


@app.before_request
def protect_running_workflow():
    if request.endpoint in TOUCH_OUTPUTS and (request.method != "GET" or request.args.get("save") == "1") and flows.active_run():
        return jsonify({"ok": False, "error": "有工作流執行緊，請等佢完成先再試"}), 409
    return None


@app.errorhandler(JsonDataError)
def handle_json_data_error(e):
    return jsonify({"ok": False, "error": str(e)}), 500


# ---------- Helpers ----------

def safe_resolve(base: Path, rel_or_name: str) -> Path:
    target = (base / rel_or_name).resolve()
    base_resolved = base.resolve()
    if base_resolved != target and base_resolved not in target.parents:
        raise ValueError("Invalid path")
    return target


def clean_py_filename(name: str) -> str:
    name = name.strip().replace("\\", "/").split("/")[-1]
    name = re.sub(r"[^a-zA-Z0-9_\-\u4e00-\u9fff.]", "_", name)
    if not name.endswith(".py"):
        name += ".py"
    if name == ".py":
        name = f"draft_{datetime.now().strftime('%Y%m%d_%H%M%S')}.py"
    return name


def record_history(kind: str, name: str, returncode: int, duration: float, summary: str, target_id: str = ""):
    try:
        history = read_json(HISTORY_PATH, [])
    except JsonDataError:
        # 紀錄檔唔重要：保留損壞檔案再重新開始，唔好令執行結果失敗
        os.replace(HISTORY_PATH, HISTORY_PATH.with_suffix(".corrupt"))
        history = []
    history.insert(
        0,
        {
            "id": uuid.uuid4().hex[:8],
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "kind": kind,
            "name": name,
            "target_id": target_id,
            "ok": returncode == 0,
            "returncode": returncode,
            "duration": round(duration, 2),
            "summary": summary[:180],
        },
    )
    write_json(HISTORY_PATH, history[:40])


IMPORT_TO_PIP = {
    "bs4": "beautifulsoup4",
    "cv2": "opencv-python",
    "docx": "python-docx",
    "fitz": "pymupdf",
    "PIL": "Pillow",
    "sklearn": "scikit-learn",
    "yaml": "PyYAML",
}


STDLIB_MODULES = set(getattr(sys, "stdlib_module_names", ()))


def detect_missing_module(stderr: str) -> str:
    m = re.search(r"ModuleNotFoundError:\s*No module named ['\"]([^'\"]+)['\"]", stderr or "")
    if not m:
        return ""
    raw = m.group(1).split(".")[0].strip()
    return IMPORT_TO_PIP.get(raw, raw)


def check_code_packages(code: str) -> dict:
    """用 AST 靜態掃描 Python 程式碼所有 import，主動找出缺少嘅第三方 pip 套件。"""
    imports = set()
    try:
        tree = ast.parse(code or "")
    except SyntaxError:
        return {"ok": True, "installed": [], "missing": [], "syntax_error": True}

    local_stems = {p.stem for p in BASE_DIR.glob("*.py")}
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                imports.add(alias.name.split(".")[0])
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            imports.add(node.module.split(".")[0])

    installed = []
    missing = []
    for mod in sorted(imports):
        if not mod or mod.startswith("_") or mod in STDLIB_MODULES or mod in local_stems:
            continue
        pip_name = IMPORT_TO_PIP.get(mod, mod)
        if importlib.util.find_spec(mod) is not None:
            installed.append(pip_name)
        else:
            missing.append(pip_name)

    return {
        "ok": True,
        "installed": sorted(set(installed)),
        "missing": sorted(set(missing)),
        "syntax_error": False,
    }


# 呢啲參數係輸出位置：維持相對路徑，由工作目錄 data_out 接收，絕不可以指返去 data_in 嘅同名檔
OUTPUT_FLAGS = {
    "--out", "--output", "--out-dir", "--output-dir", "--backup-dir", "--download-dir",
    "--dir", "--log", "--state", "--history", "--key",
}


def resolve_input_arg(flag: str, value: str, in_dir: Path, code: str, inputs=()) -> str:
    """將輸入檔名 / 資料夾轉成完整路徑：先搵輸入夾，再搵 data_out，最後搵專案根目錄。"""
    # --log / --history 喺部分工具係必填嘅輸入檔，唔係輸出
    needed_input = flag in ("--log", "--history") and re.search(
        rf"""["']{flag}["'][^\n]*(?:required=True|必填)""", code
    )
    if flag in OUTPUT_FLAGS and not needed_input:
        return str(DATA_OUT_DIR) if value == "data_out" else value
    # --csv 喺部分工具係輸入（必填，或者 tool_specs.json 列明），喺其他工具係輸出
    if flag == "--csv" and flag not in inputs and not re.search(r"""["']--csv["'],\s*required=True""", code):
        return value
    is_folder = flag == "--folder" or bool(needed_input)
    if is_folder and value in (".", "data_in"):
        return str(in_dir)
    try:
        if Path(value).is_absolute():
            return value
        for base in (in_dir, DATA_OUT_DIR, BASE_DIR):
            candidate = base / value
            if candidate.is_file() or (is_folder and candidate.is_dir()):
                return str(candidate.resolve())
    except (OSError, ValueError):
        pass  # 唔係路徑（例如日期、規則或網址）
    return value


def input_flags(stem: str) -> set[str]:
    """tool_specs.json 列明係輸入檔嘅參數。"""
    return {s.get("param") for s in (get_spec("py", stem) or {"sheets": []})["sheets"] if s["kind"] != "none"}


def resolve_cli_args(args, in_dir: Path, code: str, inputs=()) -> list[str]:
    resolved = []
    flag = ""
    for a in map(str, args):
        if a.startswith("--"):
            flag = a
            resolved.append(a)
        else:
            resolved.append(resolve_input_arg(flag, a, in_dir, code, inputs) if flag else a)
            flag = ""
    return resolved


def output_snapshot() -> dict[str, int]:
    """data_out 內嘅檔案（連一層子資料夾）及修改時間。"""
    found = {}
    for pattern in ("*", "*/*"):
        for p in DATA_OUT_DIR.glob(pattern):
            try:
                if p.is_file():
                    found[p.relative_to(DATA_OUT_DIR).as_posix()] = p.stat().st_mtime_ns
            except OSError:
                continue
    return found


# 執行中嘅輸出，俾介面即時顯示（只留喺記憶體，最多保留最近 10 次）
LIVE_RUNS: dict[str, dict] = {}
SECRET_FLAG = re.compile(r"password|passwd|pwd|secret|token", re.I)


def display_command(script_path: Path, args: list[str]) -> str:
    """畫面顯示用嘅指令；密碼類參數一律遮住。"""
    try:
        shown = [script_path.relative_to(BASE_DIR).as_posix()]
    except ValueError:
        shown = [str(script_path)]
    hide = False
    for a in args:
        flag, eq, _ = a.partition("=")
        if a.startswith("--"):
            hide = bool(SECRET_FLAG.search(flag))
            shown.append(f"{flag}=******" if hide and eq else a)
        else:
            shown.append("******" if hide else a)
            hide = False
    return "python " + subprocess.list2cmdline(shown)


TIMEOUT_RANGE = (10, 3600)
RUNNING = {"count": 0}  # 執行緊幾多個腳本；執行期間唔可以轉項目，否則輸出會走錯資料夾
RUN_LOCK = threading.Lock()


def run_python_file(script_path: Path, args=None, data_in_override: str = "", run_id: str = "", timeout: int = 0):
    with RUN_LOCK:
        RUNNING["count"] += 1
    try:
        return _run_python_file(script_path, args, data_in_override, run_id, timeout)
    finally:
        with RUN_LOCK:
            RUNNING["count"] -= 1


def _run_python_file(script_path: Path, args, data_in_override: str, run_id: str, timeout: int):
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUNBUFFERED"] = "1"  # 每行即刻送出，先可以即時顯示
    effective_in = Path(data_in_override) if (data_in_override and Path(data_in_override).is_dir()) else DATA_IN_DIR
    env["PYSTORE_DATA_IN"] = str(effective_in)
    env["PYSTORE_DATA_OUT"] = str(DATA_OUT_DIR)
    env["PYSTORE_ROOT"] = str(BASE_DIR)

    code = script_path.read_text(encoding="utf-8", errors="replace")
    # 有命令列參數嘅工具喺 data_out 執行；寫死檔名嘅舊腳本照舊喺專案根目錄執行
    work_dir = DATA_OUT_DIR if "argparse" in code else BASE_DIR
    before_out = output_snapshot()
    cli_args = resolve_cli_args(args or [], effective_in, code, input_flags(script_path.stem))
    timeout = timeout or CONFIG.get("timeout_seconds", 60)
    details = {
        "command": display_command(script_path, cli_args),
        "work_dir": str(work_dir),
        "data_in": str(effective_in),
        "started": datetime.now().strftime("%H:%M:%S"),
        "timeout": timeout,
    }
    chunks = {"stdout": [], "stderr": []}
    live: list[str] = []
    t0 = time.perf_counter()
    if re.fullmatch(r"[A-Za-z0-9-]{8,64}", run_id):
        LIVE_RUNS[run_id] = {"details": details, "lines": live, "t0": t0}
        for old in list(LIVE_RUNS)[:-10]:
            LIVE_RUNS.pop(old, None)

    def pump(stream, name):
        for line in stream:
            chunks[name].append(line)
            live.append(line)

    proc = subprocess.Popen(
        [sys.executable, str(script_path), *cli_args],
        cwd=str(work_dir),
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    readers = [threading.Thread(target=pump, args=(getattr(proc, n), n), daemon=True) for n in chunks]
    for t in readers:
        t.start()
    timeout_note = ""
    try:
        rc = proc.wait(timeout=timeout)
    except subprocess.TimeoutExpired:
        proc.kill()
        proc.wait()
        rc = -1
        timeout_note = f"執行逾時（超過 {timeout} 秒），已自動終止。"
    for t in readers:
        t.join(timeout=5)
    duration = time.perf_counter() - t0
    stdout = "".join(chunks["stdout"])
    stderr = "".join(chunks["stderr"]) + timeout_note

    after_out = [name for name, mtime in output_snapshot().items() if before_out.get(name) != mtime]
    missing = detect_missing_module(stderr)
    return {
        "ok": rc == 0,
        "returncode": rc,
        "duration": round(duration, 2),
        "stdout": stdout,
        "stderr": stderr,
        "new_outputs": sorted(after_out),
        "new_paths": [DATA_OUT_DIR / name for name in sorted(after_out)],
        "missing_module": missing,
        **details,
    }


def build_handoff_markdown():
    tools = read_json(REGISTRY_PATH, [])
    vba_mods = list_vba_modules()
    drafts = sorted([p.name for p in DRAFTS_DIR.glob("*.py")])
    ideas = read_json(IDEAS_PATH, [])
    pending_ideas = [i for i in ideas if i.get("status") != "done"]
    history = read_json(HISTORY_PATH, [])[:5]

    lines = [
        "# Office Toolbox — AI 協作交接摘要",
        f"- 專案路徑：`{BASE_DIR}`",
        "- 技術棧：Python 3.11 + Flask + pandas + openpyxl + Excel VBA (`.bas`)（請先睇 `CLAUDE.md` 同 `TASK_LOG.md`）",
        "- 回覆要求：用繁體中文（zh-hk），直接重點回答以慳 Token。",
        "",
        f"## Python 工具庫 Store（共 {len(tools)} 個）",
    ]
    for t in tools:
        lines.append(f"- `{t.get('path')}` — {t.get('title')} ({t.get('category')})")
    lines.append("")
    lines.append(f"## VBA 模組庫（共 {len(vba_mods)} 個 `.bas`）")
    for m in vba_mods:
        lines.append(f"- `{m['path']}` — {m['title']} ({m['category']}, 品質 {m['quality_score']})")
    lines.append("")
    lines.append(f"## 工作區 Drafts（共 {len(drafts)} 個）")
    if drafts:
        for d in drafts:
            lines.append(f"- `workspace/drafts/{d}`")
    else:
        lines.append("- （暫無草稿）")
    lines.append("")
    lines.append(f"## 待處理自動化建議 / 靈感（{len(pending_ideas)} 項）")
    for i in pending_ideas[:8]:
        lines.append(f"- [{i.get('status', 'todo')}] {i.get('title')} ({i.get('category')})")
    if history:
        lines.append("")
        lines.append("## 最近執行紀錄")
        for h in history:
            flag = "OK" if h.get("ok") else "ERR"
            lines.append(f"- {h.get('time')} [{flag}] {h.get('kind')}: {h.get('name')} ({h.get('duration')}s)")
    return "\n".join(lines)


def list_bucket_files(folder: Path):
    items = []
    for p in sorted(folder.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True):
        if p.is_file():
            st = p.stat()
            items.append(
                {
                    "name": p.name,
                    "size": st.st_size,
                    "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                }
            )
    return items


# ---------- Routes ----------

@app.route("/")
def index():
    return render_template(
        "index.html",
        app_name="Office Toolbox — Excel・Word・PDF 私人工具庫",
        categories=CATEGORIES,
        vba_categories=VBA_CATEGORIES,
    )


@app.route("/api/overview")
def api_overview():
    tools = read_json(REGISTRY_PATH, [])
    vba_mods = list_vba_modules()
    drafts = list(DRAFTS_DIR.glob("*.py"))
    vba_drafts = list(VBA_DRAFTS_DIR.glob("*.bas"))
    ideas = read_json(IDEAS_PATH, [])
    prompts = read_json(PROMPTS_PATH, [])
    history = read_json(HISTORY_PATH, [])[:8]
    return jsonify(
        {
            "counts": {
                "tools": len(tools),
                "vba": len(vba_mods),
                "uat": sum("UAT" in t.get("tags", []) for t in tools) + sum(m["category"] == "uat" for m in vba_mods),
                "drafts": len(drafts),
                "vba_drafts": len(vba_drafts),
                "ideas": len(ideas),
                "ideas_todo": len([i for i in ideas if i.get("status") != "done"]),
                "prompts": len(prompts),
                "data_in": len([p for p in DATA_IN_DIR.iterdir() if p.is_file()]),
                "data_out": len([p for p in DATA_OUT_DIR.iterdir() if p.is_file()]),
            },
            "categories": CATEGORIES,
            "history": history,
            "python_version": sys.version.split()[0],
        }
    )


# ----- Store APIs -----

@app.route("/api/store", methods=["GET"])
def api_store_list():
    tools = read_json(REGISTRY_PATH, [])
    category = request.args.get("category", "").strip()
    q = request.args.get("q", "").strip().lower()
    if category and category != "all":
        tools = [t for t in tools if t.get("category") == category]
    if q:
        tools = [
            t
            for t in tools
            if q in t.get("title", "").lower()
            or q in t.get("description", "").lower()
            or q in " ".join(t.get("tags", [])).lower()
            or q in t.get("path", "").lower()
        ]
    enriched = []
    stats_py = read_json(USAGE_STATS_PATH, {}).get("py", {})
    for t in tools:
        tc = dict(t)
        code = ""
        try:
            sp = safe_resolve(BASE_DIR, t["path"])
            if sp.exists():
                code = sp.read_text(encoding="utf-8", errors="replace")
        except Exception:
            pass
        tc["io_spec"] = extract_py_io_spec(code, t)
        st = stats_py.get(t.get("id", ""), {})
        tc["usage_count"] = int(st.get("count", 0))
        tc["last_used"] = st.get("last", "")
        enriched.append(tc)
    sort_by = request.args.get("sort", "default").strip().lower()
    if sort_by == "most_used":
        enriched.sort(key=lambda x: (-x["usage_count"], x.get("last_used", ""), x.get("title", "")))
    elif sort_by == "recent":
        enriched.sort(key=lambda x: (x.get("last_used", ""), x["usage_count"]), reverse=True)
    return jsonify({"tools": enriched, "categories": CATEGORIES})


@app.route("/api/store/<tool_id>", methods=["GET"])
def api_store_detail(tool_id):
    tools = read_json(REGISTRY_PATH, [])
    tool = next((t for t in tools if t.get("id") == tool_id), None)
    if not tool:
        return jsonify({"error": "搵唔到呢個工具"}), 404
    code = ""
    try:
        path = safe_resolve(BASE_DIR, tool["path"])
        if path.exists():
            code = path.read_text(encoding="utf-8")
    except Exception as e:
        code = f"# 無法讀取檔案: {e}"
    tool_out = dict(tool)
    tool_out["io_spec"] = extract_py_io_spec(code, tool)
    tool_out["params"] = extract_py_params(code, tool.get("params"))
    tool_out["packages"] = check_code_packages(code)
    presets = read_json(PRESETS_PATH, {})
    tool_out["last_params"] = presets.get(preset_key(tool_id), {})
    tool_out["has_sample"] = has_sample(get_spec("py", Path(tool["path"]).stem))
    tool_out["default_timeout"] = int(CONFIG.get("timeout_seconds", 60))
    return jsonify({"tool": tool_out, "code": code})


@app.route("/api/runs/<run_id>", methods=["GET"])
def api_run_live(run_id):
    """執行中嘅詳情同新增輸出；pos = 已經攞咗幾多行。"""
    run = LIVE_RUNS.get(run_id)
    if not run:
        return jsonify({"error": "搵唔到呢次執行"}), 404
    pos = max(0, request.args.get("pos", 0, type=int))
    lines = run["lines"][pos:]
    return jsonify({
        **run["details"],
        "elapsed": round(time.perf_counter() - run["t0"], 1),
        "text": "".join(lines),
        "pos": pos + len(lines),
    })


def preset_key(tool_id: str) -> str:
    """上次參數按項目分開記，因為入面有檔名。"""
    return tool_id if ACTIVE_PROJECT == projects.DEFAULT_ID else f"{ACTIVE_PROJECT}::{tool_id}"


def find_tool(tool_id: str):
    """回傳（工具, 腳本路徑, 錯誤回應）。"""
    tool = next((t for t in read_json(REGISTRY_PATH, []) if t.get("id") == tool_id), None)
    if not tool:
        return None, None, (jsonify({"error": "搵唔到呢個工具"}), 404)
    try:
        script_path = safe_resolve(BASE_DIR, tool["path"])
    except ValueError:
        return None, None, (jsonify({"error": "無效路徑"}), 400)
    if not script_path.exists():
        return None, None, (jsonify({"error": f"腳本唔存在: {tool['path']}"}), 404)
    return tool, script_path, None


def execute_tool(tool: dict, script_path: Path, param_values: dict, extra_args=None, data_in_override: str = "", run_id: str = "") -> dict:
    """按參數砌指令、執行、記錄；工具視窗同工作流都用呢個。"""
    code_text = script_path.read_text(encoding="utf-8", errors="replace")
    cli_args = []
    for p in extract_py_params(code_text, tool.get("params")):
        val = str(param_values.get(p.get("name"), p.get("default", ""))).strip()
        flag = p.get("flag")
        if not flag:
            continue
        if p.get("is_bool"):
            if val.lower() in ("1", "true", "yes", "y", "on"):
                cli_args.append(flag)
        elif val != "":
            cli_args.extend([flag, val])

    for ex in extra_args or []:
        eflag = str(ex.get("flag") or "").strip()
        eval_ = str(ex.get("value") or "").strip()
        if eflag:
            cli_args.append(eflag)
            if eval_ != "":
                cli_args.append(eval_)

    result = run_python_file(
        script_path, cli_args, data_in_override=data_in_override, run_id=run_id, timeout=int(tool.get("timeout_seconds") or 0)
    )
    summary_line = (result["stdout"] or result["stderr"]).strip().splitlines()
    bump_usage("py", tool["id"])
    record_history(
        "Store",
        tool["title"],
        result["returncode"],
        result["duration"],
        summary_line[0] if summary_line else "",
        target_id=tool["id"],
    )
    return result


@app.route("/api/store/<tool_id>/run", methods=["POST"])
def api_store_run(tool_id):
    tool, script_path, error = find_tool(tool_id)
    if error:
        return error
    if flows.active_run():
        return jsonify({"error": "有工作流執行緊，請等佢完成先再執行工具"}), 409
    payload = request.get_json(silent=True) or {}
    param_values = payload.get("params", {}) or {}
    # Remember last-used parameters automatically!
    if param_values:
        presets = read_json(PRESETS_PATH, {})
        presets[preset_key(tool_id)] = param_values
        write_json(PRESETS_PATH, presets)
    result = execute_tool(
        tool, script_path, param_values, payload.get("extra_args"),
        data_in_override=str(payload.get("data_in_dir") or "").strip(), run_id=str(payload.get("run_id") or ""),
    )
    result.pop("new_paths")
    return jsonify(result)


def check_tool_inputs(tool: dict, script_path: Path, values: dict, in_dir: Path | None = None, linked=()) -> dict:
    code = script_path.read_text(encoding="utf-8", errors="replace")
    params = extract_py_params(code, tool.get("params"))
    folder = in_dir or DATA_IN_DIR
    work_dir = DATA_OUT_DIR if "argparse" in code else BASE_DIR

    def resolve(flag, value):
        path = Path(resolve_input_arg(flag, value, folder, code, input_flags(script_path.stem)))
        return path if path.is_absolute() else work_dir / path

    return Checker(get_spec("py", script_path.stem), params, values, code, resolve, linked).run()


@app.route("/api/store/<tool_id>/check", methods=["POST"])
def api_store_check(tool_id):
    """執行前檢查：檔案喺唔喺度、工作表名同必填欄齊唔齊。"""
    tool, script_path, error = find_tool(tool_id)
    if error:
        return error
    data = request.get_json(silent=True) or {}
    folder = str(data.get("data_in_dir") or "").strip()
    in_dir = Path(folder) if folder and Path(folder).is_dir() else None
    return jsonify(check_tool_inputs(tool, script_path, data.get("params") or {}, in_dir))


@app.route("/api/store/<tool_id>/timeout", methods=["PATCH"])
def api_store_timeout(tool_id):
    """每個工具自己嘅時限；0 = 跟系統設定。"""
    try:
        seconds = int((request.get_json(silent=True) or {}).get("seconds") or 0)
    except (TypeError, ValueError):
        return jsonify({"ok": False, "error": "時限要係數字"}), 400
    low, high = TIMEOUT_RANGE
    if seconds and not low <= seconds <= high:
        return jsonify({"ok": False, "error": f"時限要喺 {low} 至 {high} 秒之間"}), 400
    tools = read_json(REGISTRY_PATH, [])
    tool = next((t for t in tools if t.get("id") == tool_id), None)
    if not tool:
        return jsonify({"ok": False, "error": "搵唔到呢個工具"}), 404
    if seconds:
        tool["timeout_seconds"] = seconds
    else:
        tool.pop("timeout_seconds", None)
    write_json(REGISTRY_PATH, tools)
    return jsonify({"ok": True, "timeout_seconds": seconds})


def _samples_for(kind: str, item_id: str):
    if kind == "py":
        tool, script_path, error = find_tool(item_id)
        if error:
            return None, []
        code = script_path.read_text(encoding="utf-8", errors="replace")
        return script_path.stem, build_samples(get_spec("py", script_path.stem), script_path.stem, code)
    mod = get_vba_module(item_id)
    if kind != "vba" or not mod:
        return None, []
    stem = mod["file_path"].stem
    return stem, build_samples(get_spec("vba", stem), stem, one_book=True)


@app.route("/api/samples/<kind>/<item_id>", methods=["GET"])
def api_sample_download(kind, item_id):
    """下載有齊欄名嘅空白範本；多過一個檔就包成 ZIP。"""
    stem, samples = _samples_for(kind, item_id)
    if not samples:
        return jsonify({"error": "呢個工具唔使準備表格，冇範本"}), 404
    one = len(samples) == 1
    data = samples[0]["data"] if one else zip_samples(samples)
    name = samples[0]["filename"] if one else f"{stem}_範本.zip"
    return Response(data, mimetype="application/octet-stream", headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})


@app.route("/api/samples/py/<item_id>/save", methods=["POST"])
def api_sample_save(item_id):
    """將空白範本放入輸入夾；同名檔唔會覆寫。"""
    _, samples = _samples_for("py", item_id)
    if not samples:
        return jsonify({"ok": False, "error": "呢個工具唔使準備表格，冇範本"}), 404
    saved = []
    for s in samples:
        dest = _unique_path(DATA_IN_DIR, s["filename"])
        dest.write_bytes(s["data"])
        saved.append({"flag": s["flag"], "folder": s["kind"] == "folder", "name": dest.name})
    return jsonify({"ok": True, "saved": saved})


@app.route("/api/store/<tool_id>/to_draft", methods=["POST"])
def api_store_to_draft(tool_id):
    tools = read_json(REGISTRY_PATH, [])
    tool = next((t for t in tools if t.get("id") == tool_id), None)
    if not tool:
        return jsonify({"error": "搵唔到呢個工具"}), 404
    src = safe_resolve(BASE_DIR, tool["path"])
    if not src.exists():
        return jsonify({"error": "腳本唔存在"}), 404
    dst_name = clean_py_filename(f"edit_{src.name}")
    dst = safe_resolve(DRAFTS_DIR, dst_name)
    shutil.copy2(src, dst)
    return jsonify({"ok": True, "filename": dst_name})


@app.route("/api/store/<tool_id>", methods=["DELETE"])
def api_store_delete(tool_id):
    tools = read_json(REGISTRY_PATH, [])
    tool = next((t for t in tools if t.get("id") == tool_id), None)
    if not tool:
        return jsonify({"error": "搵唔到呢個工具"}), 404
    tools = [t for t in tools if t.get("id") != tool_id]
    write_json(REGISTRY_PATH, tools)
    # Remove from favorites if pinned
    favs = read_json(FAVORITES_PATH, {"py": [], "vba": []})
    if tool_id in favs.get("py", []):
        favs["py"].remove(tool_id)
        write_json(FAVORITES_PATH, favs)
    delete_file = request.args.get("delete_file", "0") == "1"
    if delete_file:
        try:
            p = safe_resolve(BASE_DIR, tool["path"])
            if p.exists():
                p.unlink()
        except Exception:
            pass
    record_history("Store", f"移除 {tool['title']}", 0, 0.0, "已從工具庫移除" + ("（連同 .py 檔）" if delete_file else ""))
    return jsonify({"ok": True, "deleted_file": delete_file})


# ----- Workspace Drafts APIs -----

@app.route("/api/drafts", methods=["GET"])
def api_drafts_list():
    drafts = []
    for p in sorted(DRAFTS_DIR.glob("*.py"), key=lambda x: x.stat().st_mtime, reverse=True):
        st = p.stat()
        drafts.append(
            {
                "name": p.name,
                "size": st.st_size,
                "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
            }
        )
    return jsonify({"drafts": drafts})


@app.route("/api/drafts/<filename>", methods=["GET"])
def api_draft_read(filename):
    try:
        path = safe_resolve(DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    if not path.exists():
        return jsonify({"error": "草稿唔存在"}), 404
    return jsonify({"name": path.name, "code": path.read_text(encoding="utf-8")})


@app.route("/api/drafts", methods=["POST"])
def api_draft_save():
    data = request.get_json(silent=True) or {}
    filename = clean_py_filename(data.get("name", ""))
    code = data.get("code", "")
    try:
        path = safe_resolve(DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    path.write_text(code, encoding="utf-8")
    return jsonify({"ok": True, "name": filename})


@app.route("/api/drafts/<filename>", methods=["DELETE"])
def api_draft_delete(filename):
    try:
        path = safe_resolve(DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    if path.exists():
        path.unlink()
    return jsonify({"ok": True})


@app.route("/api/drafts/check", methods=["POST"])
def api_draft_check():
    data = request.get_json(silent=True) or {}
    code = data.get("code", "")
    filename = data.get("name", "draft.py")
    try:
        ast.parse(code, filename=filename)
        return jsonify({"ok": True, "message": "語法檢查通過（冇發現 SyntaxError）。"})
    except SyntaxError as e:
        return jsonify(
            {
                "ok": False,
                "message": f"第 {e.lineno} 行語法錯誤：{e.msg}",
                "line": e.lineno,
                "offset": e.offset,
            }
        )


@app.route("/api/drafts/run", methods=["POST"])
def api_draft_run():
    data = request.get_json(silent=True) or {}
    filename = clean_py_filename(data.get("name", "sandbox_run.py"))
    code = data.get("code", "")
    try:
        path = safe_resolve(DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    path.write_text(code, encoding="utf-8")
    result = run_python_file(path, run_id=str(data.get("run_id") or ""))
    summary_line = (result["stdout"] or result["stderr"]).strip().splitlines()
    record_history(
        "Workspace",
        filename,
        result["returncode"],
        result["duration"],
        summary_line[0] if summary_line else "",
        target_id=filename,
    )
    result["saved_as"] = filename
    return jsonify(result)


@app.route("/api/drafts/promote", methods=["POST"])
def api_draft_promote():
    data = request.get_json(silent=True) or {}
    filename = clean_py_filename(data.get("name", ""))
    code = data.get("code", "")
    title = (data.get("title") or "").strip()
    category = (data.get("category") or "excel").strip()
    description = (data.get("description") or "").strip()
    tags_raw = data.get("tags") or ""
    deps_raw = data.get("deps") or "標準庫 / pandas"

    if not title:
        return jsonify({"error": "請填寫工具名稱"}), 400
    if category not in CATEGORY_IDS:
        category = "excel"

    # Save draft first
    draft_path = safe_resolve(DRAFTS_DIR, filename)
    draft_path.write_text(code, encoding="utf-8")

    # Save to store/<category>/<filename>
    target_path = safe_resolve(STORE_DIR / category, filename)
    target_path.write_text(code, encoding="utf-8")
    rel_path = f"store/{category}/{filename}"

    tags = [t.strip() for t in re.split(r"[,，]", tags_raw) if t.strip()]
    deps = [d.strip() for d in re.split(r"[,，/]", deps_raw) if d.strip()]

    tools = read_json(REGISTRY_PATH, [])
    existing = next((t for t in tools if t.get("path") == rel_path), None)
    entry = {
        "id": existing["id"] if existing else f"tool_{uuid.uuid4().hex[:6]}",
        "title": title,
        "category": category,
        "path": rel_path,
        "description": description or "由 Workspace 工作區發佈嘅自訂會計腳本。",
        "tags": tags or [category],
        "dependencies": deps,
        "params": existing.get("params", []) if existing else [],
        "updated_at": datetime.now().strftime("%Y-%m-%d"),
    }
    if existing and existing.get("timeout_seconds"):
        entry["timeout_seconds"] = existing["timeout_seconds"]
    if existing:
        tools = [entry if t.get("id") == existing["id"] else t for t in tools]
    else:
        tools.append(entry)
    write_json(REGISTRY_PATH, tools)
    return jsonify({"ok": True, "tool": entry})


# ----- Workspace Files APIs -----

@app.route("/api/files", methods=["GET"])
def api_files_list():
    return jsonify(
        {
            "data_in": list_bucket_files(DATA_IN_DIR),
            "data_out": list_bucket_files(DATA_OUT_DIR),
        }
    )


@app.route("/api/files/upload", methods=["POST"])
def api_files_upload():
    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "未選擇檔案"}), 400
    saved = []
    for f in files:
        if not f.filename:
            continue
        safe_name = secure_filename(f.filename) or f"upload_{uuid.uuid4().hex[:6]}"
        # Preserve Chinese characters if original filename had them
        orig = f.filename.replace("\\", "/").split("/")[-1]
        orig = re.sub(r'[<>:"/\\|?*]', "_", orig).strip()
        final_name = orig if orig else safe_name
        dest = safe_resolve(DATA_IN_DIR, final_name)
        f.save(dest)
        saved.append(final_name)
    return jsonify({"ok": True, "saved": saved})


@app.route("/api/files/download/<bucket>/<path:filename>", methods=["GET"])
def api_files_download(bucket, filename):
    base = DATA_IN_DIR if bucket == "data_in" else DATA_OUT_DIR if bucket == "data_out" else None
    if base is None:
        return jsonify({"error": "無效目錄"}), 400
    try:
        target = safe_resolve(base, filename)
    except ValueError:
        return jsonify({"error": "無效路徑"}), 400
    if not target.exists():
        return jsonify({"error": "檔案唔存在"}), 404
    return send_from_directory(base, target.relative_to(base.resolve()).as_posix(), as_attachment=True)


@app.route("/api/pdf-files", methods=["POST"])
def api_pdf_files():
    """PDF 閱讀器清單：輸入夾、輸出夾（連子資料夾），或者用戶揀嘅資料夾。"""
    folder = str((request.get_json(silent=True) or {}).get("dir") or "").strip()
    if folder:
        if not Path(folder).is_dir():
            return jsonify({"ok": False, "error": "資料夾唔存在"}), 400
        roots = [("custom", Path(folder))]
    else:
        roots = [("data_in", DATA_IN_DIR), ("data_out", DATA_OUT_DIR)]
    files = []
    for bucket, root in roots:
        paths = root.glob("*.pdf") if bucket == "custom" else root.rglob("*.pdf")
        for p in paths:
            if p.is_file():
                st = p.stat()
                files.append({"bucket": bucket, "name": p.relative_to(root).as_posix(), "size": st.st_size, "mtime": st.st_mtime})
    files.sort(key=lambda f: -f["mtime"])
    return jsonify({"ok": True, "files": files[:300], "total": len(files)})


@app.route("/api/files/preview/<bucket>/<path:filename>", methods=["GET"])
def api_files_preview(bucket, filename):
    """喺瀏覽器內開 PDF（唔會下載）。bucket=custom 時用 ?dir= 指定資料夾。"""
    folder = request.args.get("dir", "").strip()
    base = {"data_in": DATA_IN_DIR, "data_out": DATA_OUT_DIR, "custom": Path(folder) if folder else None}.get(bucket)
    if base is None or not base.is_dir():
        return jsonify({"error": "無效目錄"}), 400
    try:
        target = safe_resolve(base, filename)
    except ValueError:
        return jsonify({"error": "無效路徑"}), 400
    if target.suffix.lower() != ".pdf":
        return jsonify({"error": "只可以預覽 PDF"}), 400
    if not target.is_file():
        return jsonify({"error": "檔案唔存在"}), 404
    resp = send_from_directory(target.parent, target.name, mimetype="application/pdf", as_attachment=False)
    resp.headers["X-Content-Type-Options"] = "nosniff"
    return resp


@app.route("/api/files/<bucket>/<path:filename>", methods=["DELETE"])
def api_files_delete(bucket, filename):
    base = DATA_IN_DIR if bucket == "data_in" else DATA_OUT_DIR if bucket == "data_out" else None
    if base is None:
        return jsonify({"error": "無效目錄"}), 400
    try:
        target = safe_resolve(base, filename)
    except ValueError:
        return jsonify({"error": "無效路徑"}), 400
    if target.exists():
        target.unlink()
    return jsonify({"ok": True})


def resolve_configured_dir(raw_path: str, fallback: Path) -> Path:
    s = (raw_path or "").strip()
    if not s:
        return fallback
    p = Path(s)
    if not p.is_absolute():
        p = BASE_DIR / p
    return p


@app.route("/api/settings", methods=["GET"])
def api_settings_get():
    return jsonify(
        {
            "ok": True,
            "settings": {
                "app_name": CONFIG.get("app_name", "Office Toolbox"),
                "data_in_dir": str(CONFIG.get("data_in_dir", "workspace/data_in")),
                "data_out_dir": str(CONFIG.get("data_out_dir", "workspace/data_out")),
                "resolved_data_in": str(resolve_configured_dir(CONFIG.get("data_in_dir", ""), DATA_IN_DIR)),
                "resolved_data_out": str(resolve_configured_dir(CONFIG.get("data_out_dir", ""), DATA_OUT_DIR)),
                "project": projects.get_project(ACTIVE_PROJECT)["name"] if ACTIVE_PROJECT != projects.DEFAULT_ID else "",
                "timeout_seconds": int(CONFIG.get("timeout_seconds", 60)),
                "auto_reload": bool(CONFIG.get("auto_reload", False)),
                "port": int(CONFIG.get("port", 5050)),
            },
        }
    )


@app.route("/api/settings", methods=["POST"])
def api_settings_save():
    global DATA_IN_DIR, DATA_OUT_DIR
    data = request.get_json(silent=True) or {}

    new_in_raw = (data.get("data_in_dir") or "workspace/data_in").strip()
    new_out_raw = (data.get("data_out_dir") or "workspace/data_out").strip()
    try:
        timeout_sec = max(10, min(600, int(data.get("timeout_seconds", CONFIG.get("timeout_seconds", 60)))))
    except (ValueError, TypeError):
        timeout_sec = 60
    auto_reload = bool(data.get("auto_reload", CONFIG.get("auto_reload", False)))

    new_in = resolve_configured_dir(new_in_raw, BASE_DIR / "workspace" / "data_in")
    new_out = resolve_configured_dir(new_out_raw, BASE_DIR / "workspace" / "data_out")

    try:
        new_in.mkdir(parents=True, exist_ok=True)
        new_out.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        return jsonify({"ok": False, "error": f"無法建立或存取資料夾：{e}"}), 400

    if busy() and (new_in, new_out) != (DATA_IN_DIR, DATA_OUT_DIR) and ACTIVE_PROJECT == projects.DEFAULT_ID:
        return jsonify({"ok": False, "error": "有工具執行緊，完成後先可以改資料夾"}), 409

    CONFIG["data_in_dir"] = new_in_raw
    CONFIG["data_out_dir"] = new_out_raw
    CONFIG["timeout_seconds"] = timeout_sec
    CONFIG["auto_reload"] = auto_reload
    write_json(CONFIG_PATH, CONFIG)

    # Apply live immediately without needing restart!（揀咗項目就繼續用項目自己嘅資料夾）
    if ACTIVE_PROJECT == projects.DEFAULT_ID:
        DATA_IN_DIR = new_in
        DATA_OUT_DIR = new_out
    record_history("Settings", "更新設定", 0, 0.0, f"IN={new_in_raw} | OUT={new_out_raw}")

    return jsonify(
        {
            "ok": True,
            "settings": {
                "data_in_dir": new_in_raw,
                "data_out_dir": new_out_raw,
                "resolved_data_in": str(new_in),
                "resolved_data_out": str(new_out),
                "timeout_seconds": timeout_sec,
                "auto_reload": auto_reload,
            },
        }
    )


# ----- 項目 / 期間資料夾 -----

def busy() -> bool:
    return RUNNING["count"] > 0 or flows.active_run() is not None


def projects_state() -> dict:
    return {
        "ok": True,
        "active": ACTIVE_PROJECT,
        "projects": projects.list_projects(),
        "types": [{"id": k, "label": v} for k, v in projects.TYPES.items()],
        "data_in": str(DATA_IN_DIR),
        "data_out": str(DATA_OUT_DIR),
        "warning": projects.load_error(),
    }


def switch_project(pid: str) -> None:
    global ACTIVE_PROJECT, DATA_IN_DIR, DATA_OUT_DIR
    if pid == projects.DEFAULT_ID:
        in_dir = resolve_configured_dir(CONFIG.get("data_in_dir", ""), BASE_DIR / "workspace" / "data_in")
        out_dir = resolve_configured_dir(CONFIG.get("data_out_dir", ""), BASE_DIR / "workspace" / "data_out")
    else:
        in_dir, out_dir = projects.project_dirs(pid)
    in_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    CONFIG["active_project"] = pid
    write_json(CONFIG_PATH, CONFIG)
    ACTIVE_PROJECT, DATA_IN_DIR, DATA_OUT_DIR = pid, in_dir, out_dir


@app.route("/api/projects", methods=["GET", "POST"])
def api_projects():
    if request.method == "GET":
        return jsonify(projects_state())
    if busy():
        return jsonify({"ok": False, "error": "有工具執行緊，完成後先可以開新項目"}), 409
    data = request.get_json(silent=True) or {}
    try:
        item = projects.create_project(str(data.get("name") or ""), str(data.get("type") or "other"))
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    switch_project(item["id"])
    return jsonify({**projects_state(), "created": item})


@app.route("/api/projects/active", methods=["POST"])
def api_projects_switch():
    pid = str((request.get_json(silent=True) or {}).get("id") or "")
    if not projects.get_project(pid):
        return jsonify({"ok": False, "error": "搵唔到呢個項目"}), 404
    if busy():
        return jsonify({"ok": False, "error": "有工具執行緊，完成後先可以轉項目"}), 409
    switch_project(pid)
    return jsonify(projects_state())


@app.route("/api/projects/remove", methods=["POST"])
def api_projects_remove():
    pid = str((request.get_json(silent=True) or {}).get("id") or "")
    if busy():
        return jsonify({"ok": False, "error": "有工具執行緊，完成後先可以移除項目"}), 409
    try:
        kept = projects.remove_project(pid)
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    if pid == ACTIVE_PROJECT:
        switch_project(projects.DEFAULT_ID)
    return jsonify({**projects_state(), "kept_folder": kept})


@app.route("/api/open-folder/<bucket>", methods=["POST"])
def api_open_folder(bucket):
    mapping = {
        "data_in": DATA_IN_DIR,
        "data_out": DATA_OUT_DIR,
        "drafts": DRAFTS_DIR,
        "store": STORE_DIR,
        "root": BASE_DIR,
    }
    target = mapping.get(bucket)
    if not target:
        return jsonify({"error": "無效資料夾"}), 400
    try:
        if sys.platform == "win32":
            os.startfile(str(target))
        return jsonify({"ok": True, "path": str(target)})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/pick-folder", methods=["POST"])
def api_pick_folder():
    """開啟本機原生資料夾選擇視窗（Windows），方便直接揀選其他資料夾作輸入來源。"""
    picker_code = (
        "import tkinter as tk\n"
        "from tkinter import filedialog\n"
        "root = tk.Tk()\n"
        "root.withdraw()\n"
        "root.attributes('-topmost', True)\n"
        "path = filedialog.askdirectory(title='選擇輸入資料夾')\n"
        "print(path or '')\n"
    )
    cmd = [sys.executable, "-c", picker_code]
    if importlib.util.find_spec("tkinter") is None:  # 內附（embeddable）Python 冇 tkinter，改用 Windows 視窗
        cmd = [
            "powershell", "-NoProfile", "-STA", "-Command",
            "[Console]::OutputEncoding = [Text.Encoding]::UTF8; "
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$o = New-Object System.Windows.Forms.Form -Property @{TopMost = $true}; "
            "$d = New-Object System.Windows.Forms.FolderBrowserDialog; "
            "if ($d.ShowDialog($o) -eq 'OK') { [Console]::Write($d.SelectedPath) }",
        ]
    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
        )
        chosen = (proc.stdout or "").strip().lstrip("\ufeff")
        if not chosen and proc.returncode:
            return jsonify({"ok": False, "error": "無法開啟資料夾視窗，請將檔案放入 workspace/data_in"}), 500
        if not chosen:
            return jsonify({"ok": False, "cancelled": True})
        p = Path(chosen)
        if not p.is_dir():
            return jsonify({"ok": False, "error": "所選路徑唔係有效資料夾"})
        files = sorted([f.name for f in p.iterdir() if f.is_file()])[:80]
        return jsonify({"ok": True, "path": str(p), "files": files})
    except Exception as e:
        return jsonify({"ok": False, "error": f"無法開啟資料夾視窗：{e}"}), 500


@app.route("/api/list-custom-folder", methods=["POST"])
def api_list_custom_folder():
    data = request.get_json(silent=True) or {}
    folder = (data.get("path") or "").strip()
    if not folder or not Path(folder).is_dir():
        return jsonify({"ok": False, "error": "資料夾唔存在"}), 400
    files = sorted([f.name for f in Path(folder).iterdir() if f.is_file()])[:80]
    return jsonify({"ok": True, "path": folder, "files": files})


# ----- Suggest APIs -----

IDEA_STATUSES = {"todo", "drafting", "done"}  # 介面顯示：Thinking / WIP / Done

@app.route("/api/suggest/ideas", methods=["GET"])
def api_ideas_list():
    return jsonify({"ideas": read_json(IDEAS_PATH, []), "categories": CATEGORIES})


@app.route("/api/suggest/ideas", methods=["POST"])
def api_ideas_add():
    data = request.get_json(silent=True) or {}
    title = (data.get("title") or "").strip()
    if not title:
        return jsonify({"error": "請輸入建議標題"}), 400
    ideas = read_json(IDEAS_PATH, [])
    idea = {
        "id": f"idea_{uuid.uuid4().hex[:6]}",
        "title": title,
        "category": data.get("category", "excel"),
        "difficulty": data.get("difficulty", "中"),
        "time_saved": data.get("time_saved", "每週 30 分鐘"),
        "dependencies": data.get("dependencies", "pandas, openpyxl"),
        "description": (data.get("description") or "").strip(),
        "status": "todo",
        "custom": True,
    }
    ideas.insert(0, idea)
    write_json(IDEAS_PATH, ideas)
    return jsonify({"ok": True, "idea": idea})


@app.route("/api/suggest/ideas/<idea_id>", methods=["PATCH"])
def api_ideas_update(idea_id):
    data = request.get_json(silent=True) or {}
    if "status" in data and data["status"] not in IDEA_STATUSES:
        return jsonify({"ok": False, "error": "無效狀態"}), 400
    ideas = read_json(IDEAS_PATH, [])
    found = None
    for item in ideas:
        if item.get("id") == idea_id:
            if "status" in data:
                item["status"] = data["status"]
            if "description" in data:
                item["description"] = data["description"]
            found = item
            break
    if not found:
        return jsonify({"error": "搵唔到呢項建議"}), 404
    write_json(IDEAS_PATH, ideas)
    return jsonify({"ok": True, "idea": found})


@app.route("/api/suggest/ideas/<idea_id>", methods=["DELETE"])
def api_ideas_delete(idea_id):
    ideas = read_json(IDEAS_PATH, [])
    ideas = [i for i in ideas if i.get("id") != idea_id]
    write_json(IDEAS_PATH, ideas)
    return jsonify({"ok": True})


@app.route("/api/suggest/ideas/<idea_id>/scaffold", methods=["POST"])
def api_ideas_scaffold(idea_id):
    ideas = read_json(IDEAS_PATH, [])
    idea = next((i for i in ideas if i.get("id") == idea_id), None)
    if not idea:
        return jsonify({"error": "搵唔到呢項建議"}), 404

    slug = re.sub(r"[^a-zA-Z0-9]+", "_", idea["id"]).strip("_").lower()
    filename = clean_py_filename(f"draft_{slug}.py")
    code = f'''"""
{idea["title"]}
分類：{idea.get("category", "")}
建議套件：{idea.get("dependencies", "標準庫")}
說明：{idea.get("description", "")}
"""
import os
from pathlib import Path

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    DATA_OUT.mkdir(parents=True, exist_ok=True)
    print(f"啟動草稿：{idea['title']}")
    print(f"輸入資料夾：{{DATA_IN}}")
    print(f"輸出資料夾：{{DATA_OUT}}")

    # TODO: 喺呢度寫你嘅會計自動化邏輯
    files = [p.name for p in DATA_IN.iterdir() if p.is_file()]
    print(f"目前 data_in 有 {{len(files)}} 個檔案：{{files}}")


if __name__ == "__main__":
    main()
'''
    draft_path = safe_resolve(DRAFTS_DIR, filename)
    draft_path.write_text(code, encoding="utf-8")
    idea["status"] = "drafting"
    write_json(IDEAS_PATH, ideas)
    return jsonify({"ok": True, "filename": filename})


@app.route("/api/suggest/prompts", methods=["GET"])
def api_prompts_list():
    return jsonify({"prompts": read_json(PROMPTS_PATH, [])})


@app.route("/api/suggest/export-batch", methods=["GET"])
def api_suggest_export_batch():
    kind = (request.args.get("kind") or "both").strip().lower()
    status_filter = (request.args.get("status") or "todo").strip().lower()
    try:
        limit = int(request.args.get("limit") or 10)
    except ValueError:
        limit = 10

    py_all = read_json(IDEAS_PATH, []) if kind in ("py", "both") else []
    vba_all = read_json(VBA_SUGGEST_PATH, []) if kind in ("vba", "both") else []

    if status_filter == "todo":
        py_list = [x for x in py_all if x.get("status", "todo") != "done"]
        vba_list = [x for x in vba_all if x.get("status", "todo") != "done"]
    else:
        py_list = py_all
        vba_list = vba_all

    if limit > 0:
        py_list = py_list[:limit]
        vba_list = vba_list[:limit]

    lines = [
        "# Office Toolbox — 批量開發建議任務（Batch Prompt）",
        "",
        "請用繁體中文（zh-hk）一次過幫我寫出以下待辦工具，方便我直接貼返入 **「📥 批量匯入」**：",
        "- 每個工具用獨立標題 `### <檔名.py>` 或 `### <mod_名稱.bas>` 起頭，並用 fenced code block（` ```python ` / ` ```vba `）包住。",
        "- **Python**：docstring 頂部寫清楚 `(covers <ID>)`、`Input :`、`Output:`、範例指令，並使用 `argparse`。",
        "- **VBA**：頂部寫清楚 `Attribute VB_Name`、`@Title`、`@App: Excel/Word`、`@Macro`、`@Covers: <ID>`、`Option Explicit`、頂部 `Private Const` 設定區、錯誤處理與 `CleanExit` 還原。",
        "",
    ]
    if py_list:
        lines.append(f"## Python 待辦建議（{len(py_list)} 項）")
        for x in py_list:
            deps = x.get("dependencies", "標準庫")
            lines.append(f"- **`{x.get('id')}`** — {x.get('title')}｜套件：`{deps}`｜{x.get('description', '')}")
        lines.append("")
    if vba_list:
        lines.append(f"## VBA 待辦建議（{len(vba_list)} 項）")
        for x in vba_list:
            app_lbl = x.get("app", "Excel")
            lines.append(f"- **`{x.get('id')}`** — {x.get('title')}｜用喺：`{app_lbl}`｜{x.get('summary', '')}")
        lines.append("")

    md = "\n".join(lines)
    return jsonify(
        {
            "ok": True,
            "py_count": len(py_list),
            "vba_count": len(vba_list),
            "total": len(py_list) + len(vba_list),
            "markdown": md,
        }
    )


@app.route("/api/handoff", methods=["GET"])
def api_handoff():
    return jsonify({"markdown": build_handoff_markdown()})


# ----- Auto Doc Analyzer APIs -----

@app.route("/api/docs/generate", methods=["POST"])
def api_docs_generate():
    result = generate_store_docs(base_dir=BASE_DIR, write_files=True)
    record_history(
        "DocCheck",
        "產生 store/DOCS.md",
        0,
        0.0,
        f"共分析 {result['count']} 個腳本（提示 {result['warning_count']} 項）",
    )
    return jsonify(result)


@app.route("/api/docs/store/<tool_id>", methods=["GET"])
def api_docs_single_tool(tool_id):
    tools = read_json(REGISTRY_PATH, [])
    tool = next((t for t in tools if t.get("id") == tool_id), None)
    if not tool:
        return jsonify({"error": "搵唔到呢個工具"}), 404
    try:
        script_path = safe_resolve(BASE_DIR, tool["path"])
    except ValueError:
        return jsonify({"error": "無效路徑"}), 400
    if not script_path.exists():
        return jsonify({"error": "腳本唔存在"}), 404
    info = analyze_python_file(script_path, meta=tool, base_dir=BASE_DIR)
    md = render_script_md(info)
    saved_files = []
    if request.args.get("save") == "1":
        docs_dir = STORE_DIR / "docs"
        docs_dir.mkdir(parents=True, exist_ok=True)
        DATA_OUT_DIR.mkdir(parents=True, exist_ok=True)
        md_name = f"{script_path.stem}.md"
        (docs_dir / f"{script_path.parent.name}__{md_name}").write_text(md, encoding="utf-8")
        (DATA_OUT_DIR / md_name).write_text(md, encoding="utf-8")
        saved_files = [f"store/docs/{script_path.parent.name}__{md_name}", md_name]
        record_history("DocCheck", f"匯出 {md_name}", 0, 0.0, info["path"], target_id=tool_id)
    return jsonify(
        {
            "ok": True,
            "title": info["title"],
            "path": info["path"],
            "markdown": md,
            "saved_files": saved_files,
            "download_name": f"{script_path.stem}.md" if saved_files else "",
            "info": info,
        }
    )


@app.route("/api/docs/vba/<mod_id>", methods=["POST"])
def api_docs_single_vba(mod_id):
    mod = get_vba_module(mod_id)
    if not mod:
        return jsonify({"ok": False, "error": "搵唔到呢個 VBA 模組"}), 404
    md = render_vba_md(mod)
    VBA_DOCS_DIR.mkdir(parents=True, exist_ok=True)
    DATA_OUT_DIR.mkdir(parents=True, exist_ok=True)
    md_name = f"{mod['file_path'].stem}.md"
    (VBA_DOCS_DIR / md_name).write_text(md, encoding="utf-8")
    (DATA_OUT_DIR / md_name).write_text(md, encoding="utf-8")
    record_history("DocCheck", f"匯出 {md_name}", 0, 0.0, mod["path"])
    return jsonify(
        {
            "ok": True,
            "title": mod["title"],
            "path": mod["path"],
            "markdown": md,
            "download_name": md_name,
        }
    )


@app.route("/api/docs/hub-manual", methods=["POST"])
def api_docs_hub_manual():
    """一鍵產生合併版《總使用手冊》HUB_MANUAL.md（涵蓋全部 Python + VBA 工具）。"""
    tools = read_json(REGISTRY_PATH, [])
    mods = list_vba_modules()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    lines = [
        "# Office Toolbox — 總使用手冊（自動產生）",
        "",
        f"> 產生時間：`{now_str}` · Python 工具：**{len(tools)}** 個 · VBA 模組：**{len(mods)}** 個",
        "",
        "## 一、Python 工具總表",
        "",
        "| ID | 工具名稱 | 分類 | 路徑 | 依賴套件 |",
        "| --- | --- | --- | --- | --- |",
    ]
    for t in tools:
        cid = ", ".join(t.get("covers_ids", [])) or t.get("id", "")
        deps = ", ".join(t.get("dependencies", [])) if isinstance(t.get("dependencies"), list) else str(t.get("dependencies", ""))
        lines.append(f"| `{cid}` | {t.get('title')} | `{t.get('category')}` | `{t.get('path')}` | {deps} |")

    lines.extend([
        "",
        "## 二、VBA 模組總表",
        "",
        "| ID | 模組名稱 | 用喺 | 巨集 | 品質 | 檔案 |",
        "| --- | --- | --- | --- | --- | --- |",
    ])
    for m in mods:
        lines.append(
            f"| `{m.get('covers') or m['id']}` | {m['title']} | {m.get('app', 'Excel')} | `{m.get('macro', '-')}` | {m['quality_score']} | `{m['path']}` |"
        )

    full_md = "\n".join(lines) + "\n"
    (BASE_DIR / "HUB_MANUAL.md").write_text(full_md, encoding="utf-8")
    DATA_OUT_DIR.mkdir(parents=True, exist_ok=True)
    (DATA_OUT_DIR / "HUB_MANUAL.md").write_text(full_md, encoding="utf-8")
    record_history("DocCheck", "產生 HUB_MANUAL.md", 0, 0.0, f"PY {len(tools)} + VBA {len(mods)}")
    return jsonify({"ok": True, "py_count": len(tools), "vba_count": len(mods), "markdown": full_md, "download_name": "HUB_MANUAL.md"})


# ----- Favorites / Presets / Data Masking / Cleanup APIs -----

@app.route("/api/favorites", methods=["GET"])
def api_favorites_get():
    favs = read_json(FAVORITES_PATH, {"py": [], "vba": []})
    return jsonify({"ok": True, "favorites": favs})


@app.route("/api/favorites/toggle", methods=["POST"])
def api_favorites_toggle():
    data = request.get_json(silent=True) or {}
    kind = "vba" if data.get("kind") == "vba" else "py"
    item_id = (data.get("id") or "").strip()
    if not item_id:
        return jsonify({"ok": False, "error": "缺少 ID"}), 400
    favs = read_json(FAVORITES_PATH, {"py": [], "vba": []})
    lst = favs.setdefault(kind, [])
    if item_id in lst:
        lst.remove(item_id)
        pinned = False
    else:
        lst.append(item_id)
        pinned = True
    write_json(FAVORITES_PATH, favs)
    return jsonify({"ok": True, "kind": kind, "id": item_id, "pinned": pinned, "favorites": favs})


@app.route("/api/store/<tool_id>/presets", methods=["DELETE"])
def api_store_preset_reset(tool_id):
    presets = read_json(PRESETS_PATH, {})
    presets.pop(preset_key(tool_id), None)
    write_json(PRESETS_PATH, presets)
    return jsonify({"ok": True})


@app.route("/api/mask-file", methods=["POST"])
def api_mask_file():
    data = request.get_json(silent=True) or {}
    filename = (data.get("filename") or "").strip()
    cols_raw = data.get("columns") or ""
    prefix = (data.get("prefix") or "MASK").strip()
    cols = [c.strip() for c in re.split(r"[,，]", cols_raw) if c.strip()]
    if not filename or not cols:
        return jsonify({"ok": False, "error": "請填寫輸入檔名同至少一個要匿名化嘅欄位名"}), 400
    try:
        src = safe_resolve(DATA_IN_DIR, filename)
    except ValueError:
        return jsonify({"ok": False, "error": "無效檔名"}), 400
    res = mask_table_file(src, DATA_OUT_DIR, cols, prefix=prefix)
    if res.get("ok"):
        record_history("Workspace", f"脫敏 {filename}", 0, 0.0, f"輸出 {res['masked_file']}")
    return jsonify(res)


@app.route("/api/settings/clear-data-out", methods=["POST"])
def api_clear_data_out():
    removed = 0
    if DATA_OUT_DIR.exists():
        for p in DATA_OUT_DIR.iterdir():
            try:
                if p.is_file():
                    p.unlink()
                    removed += 1
            except Exception:
                pass
    record_history("Settings", "清理 data_out", 0, 0.0, f"已移除 {removed} 個暫存檔")
    return jsonify({"ok": True, "removed": removed})


@app.route("/api/docs/draft", methods=["POST"])
def api_docs_draft():
    data = request.get_json(silent=True) or {}
    filename = clean_py_filename(data.get("name", "draft.py"))
    code = data.get("code", "")
    try:
        draft_path = safe_resolve(DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    draft_path.write_text(code, encoding="utf-8")
    info = analyze_python_file(draft_path, meta={"title": filename, "category": "workspace"}, base_dir=BASE_DIR)
    md = render_script_md(info)
    return jsonify({"ok": True, "title": filename, "path": info["path"], "markdown": md, "info": info})


# ----- VBA Store APIs (integrated from vba_store/) -----

@app.route("/api/vba", methods=["GET"])
def api_vba_list():
    category = request.args.get("category", "").strip()
    q = request.args.get("q", "").strip()
    sort_by = request.args.get("sort", "default").strip().lower()
    mods = list_vba_modules(category=category, q=q)
    stats_vba = read_json(USAGE_STATS_PATH, {}).get("vba", {})
    for m in mods:
        st = stats_vba.get(m.get("id", ""), {})
        m["usage_count"] = int(st.get("count", 0))
        m["last_used"] = st.get("last", "")
    if sort_by == "most_used":
        mods.sort(key=lambda x: (-x["usage_count"], x.get("last_used", ""), x.get("title", "")))
    elif sort_by == "recent":
        mods.sort(key=lambda x: (x.get("last_used", ""), x["usage_count"]), reverse=True)
    return jsonify({"modules": mods, "categories": VBA_CATEGORIES})


@app.route("/api/vba-categories", methods=["GET", "POST"])
def api_vba_categories():
    if request.method == "GET":
        return jsonify({"ok": True, "categories": reload_vba_categories()})
    data = request.get_json(silent=True) or {}
    try:
        cat = add_vba_category(str(data.get("label") or ""), str(data.get("icon") or ""))
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    return jsonify({"ok": True, "category": cat, "categories": VBA_CATEGORIES})


@app.route("/api/vba-categories/<cat_id>", methods=["DELETE"])
def api_vba_category_delete(cat_id):
    try:
        delete_vba_category(cat_id)
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    return jsonify({"ok": True, "categories": VBA_CATEGORIES})


@app.route("/api/vba/<mod_id>", methods=["PATCH"])
def api_vba_set_category(mod_id):
    """改模組分類：只改檔頭 @Category，檔案位置同 ID 不變。"""
    mod = get_vba_module(mod_id)
    if not mod:
        return jsonify({"ok": False, "error": "搵唔到呢個 VBA 模組"}), 404
    category = str((request.get_json(silent=True) or {}).get("category") or "").strip()
    if category not in {c["id"] for c in VBA_CATEGORIES}:
        return jsonify({"ok": False, "error": "冇呢個分類"}), 400
    path = mod["file_path"]
    raw = path.read_bytes().decode("utf-8")
    code = raw.replace("\r\n", "\n")
    if "@Category:" not in code:
        code = _ensure_vba_header(code, mod["vb_name"], mod["title"], category, [])
    code = _set_vba_tag(code, "Category", category)
    path.write_bytes((code.replace("\n", "\r\n") if "\r\n" in raw else code).encode("utf-8"))
    record_history("VBA", f"改分類 {path.name}", 0, 0.0, category)
    return jsonify({"ok": True, "category": category})


@app.route("/api/vba/<mod_id>", methods=["GET"])
def api_vba_detail(mod_id):
    mod = get_vba_module(mod_id)
    if not mod:
        return jsonify({"error": "搵唔到呢個 VBA 模組"}), 404
    mod_out = {k: v for k, v in mod.items() if k != "file_path"}
    mod_out["has_sample"] = has_sample(get_spec("vba", mod["file_path"].stem))
    return jsonify({"module": mod_out})


@app.route("/api/vba/<mod_id>/download", methods=["GET"])
def api_vba_download(mod_id):
    mod = get_vba_module(mod_id)
    if not mod:
        return jsonify({"error": "搵唔到呢個 VBA 模組"}), 404
    bump_usage("vba", mod_id)
    fp = mod["file_path"]
    return send_from_directory(fp.parent, fp.name, as_attachment=True)


@app.route("/api/vba/<mod_id>", methods=["DELETE"])
def api_vba_delete(mod_id):
    mod = get_vba_module(mod_id)
    if not mod:
        return jsonify({"ok": False, "error": "搵唔到呢個 VBA 模組"}), 404
    fp = mod["file_path"]
    try:
        safe_resolve(VBA_STORE_DIR, fp.relative_to(VBA_STORE_DIR).as_posix())
        if fp.exists():
            fp.unlink()
        if request.args.get("delete_doc", "1") == "1":
            doc_p = VBA_DOCS_DIR / f"{fp.stem}.md"
            if doc_p.exists():
                doc_p.unlink()
        # Remove from favorites if pinned
        favs = read_json(FAVORITES_PATH, {"py": [], "vba": []})
        if mod_id in favs.get("vba", []):
            favs["vba"].remove(mod_id)
            write_json(FAVORITES_PATH, favs)
        record_history("VBA", f"刪除 {mod['filename']}", 0, 0.0, f"已刪除 {mod['path']}")
        return jsonify({"ok": True, "deleted": mod["filename"]})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/vba/check", methods=["POST"])
def api_vba_check():
    data = request.get_json(silent=True) or {}
    code = data.get("code", "")
    return jsonify(check_vba_quality(code))


@app.route("/api/vba/index-md", methods=["GET"])
def api_vba_index_md():
    return jsonify({"ok": True, "markdown": generate_vba_index_md()})


@app.route("/api/suggest/vba", methods=["GET"])
def api_suggest_vba():
    return jsonify({"suggestions": list_vba_suggestions()})


@app.route("/api/suggest/vba", methods=["POST"])
def api_suggest_vba_add():
    data = request.get_json(silent=True) or {}
    title = (data.get("title") or "").strip()
    if not title:
        return jsonify({"ok": False, "error": "請輸入 VBA 建議標題"}), 400
    category = (data.get("category") or "reconciliation").strip()
    target_app = (data.get("app") or "Excel").strip()
    difficulty = (data.get("difficulty") or "中").strip()
    summary = (data.get("summary") or "").strip()
    time_saved = (data.get("time_saved") or "每週 30 分鐘").strip()

    items = read_json(VBA_SUGGEST_PATH, [])
    new_id = f"vba_c_{uuid.uuid4().hex[:5]}"
    prompt = (
        f"請用繁體中文 (zh-hk) 寫一份 {target_app} VBA 模組（`.bas`），跟使用說明_草稿標準：\n"
        f"- ID / @Covers: {new_id}\n"
        f"- @Title: {title}\n"
        f"- @Category: {category}\n"
        f"- @App: {target_app}\n"
        f"- 需求與準備資料：{summary or title}\n"
        "必須包含：Attribute VB_Name、Option Explicit、頂部 Private Const 設定區、On Error GoTo ErrHandler、CleanExit 還原 ScreenUpdating/EnableEvents/Calculation，盡量避免 Select/Activate。"
    )
    entry = {
        "id": new_id,
        "title": title,
        "category": category,
        "app": target_app,
        "priority": "medium",
        "difficulty": difficulty,
        "timeSaved": time_saved,
        "summary": summary,
        "status": "todo",
        "custom": True,
        "prompt": prompt,
    }
    items.insert(0, entry)
    write_json(VBA_SUGGEST_PATH, items)
    return jsonify({"ok": True, "suggestion": entry})


@app.route("/api/suggest/vba/<sug_id>", methods=["PATCH"])
def api_suggest_vba_update(sug_id):
    status = (request.get_json(silent=True) or {}).get("status")
    if status not in IDEA_STATUSES:
        return jsonify({"ok": False, "error": "無效狀態"}), 400
    items = read_json(VBA_SUGGEST_PATH, [])
    item = next((x for x in items if x.get("id") == sug_id), None)
    if not item:
        return jsonify({"ok": False, "error": "搵唔到呢項建議"}), 404
    item["status"] = status
    write_json(VBA_SUGGEST_PATH, items)
    return jsonify({"ok": True})


@app.route("/api/suggest/vba/<sug_id>", methods=["DELETE"])
def api_suggest_vba_delete(sug_id):
    items = read_json(VBA_SUGGEST_PATH, [])
    items = [x for x in items if x.get("id") != sug_id]
    write_json(VBA_SUGGEST_PATH, items)
    return jsonify({"ok": True})


# ----- VBA Workspace Drafts APIs -----

@app.route("/api/vba-drafts", methods=["GET"])
def api_vba_drafts_list():
    items = []
    if VBA_DRAFTS_DIR.exists():
        for p in sorted(VBA_DRAFTS_DIR.glob("*.bas"), key=lambda x: x.stat().st_mtime, reverse=True):
            st = p.stat()
            items.append(
                {
                    "name": p.name,
                    "size": st.st_size,
                    "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                }
            )
    return jsonify({"drafts": items})


@app.route("/api/vba-drafts/<filename>", methods=["GET"])
def api_vba_draft_read(filename):
    try:
        path = safe_resolve(VBA_DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    if not path.exists():
        return jsonify({"error": "VBA 草稿唔存在"}), 404
    code = path.read_text(encoding="utf-8", errors="replace")
    return jsonify({"name": path.name, "code": code, "quality": check_vba_quality(code)})


@app.route("/api/vba-drafts", methods=["POST"])
def api_vba_draft_save():
    data = request.get_json(silent=True) or {}
    filename = _clean_bas_filename(data.get("name") or "mod_Draft.bas")
    code = data.get("code", "")
    try:
        path = safe_resolve(VBA_DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    path.write_text(code, encoding="utf-8")
    return jsonify({"ok": True, "name": filename, "quality": check_vba_quality(code)})


@app.route("/api/vba-drafts/<filename>", methods=["DELETE"])
def api_vba_draft_delete(filename):
    try:
        path = safe_resolve(VBA_DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    if path.exists():
        path.unlink()
    return jsonify({"ok": True})


@app.route("/api/vba-drafts/download/<filename>", methods=["GET"])
def api_vba_draft_download(filename):
    try:
        path = safe_resolve(VBA_DRAFTS_DIR, filename)
    except ValueError:
        return jsonify({"error": "無效檔名"}), 400
    if not path.exists():
        return jsonify({"error": "VBA 草稿唔存在"}), 404
    return send_from_directory(VBA_DRAFTS_DIR, path.name, as_attachment=True)


@app.route("/api/vba-drafts/promote", methods=["POST"])
def api_vba_draft_promote():
    data = request.get_json(silent=True) or {}
    filename = _clean_bas_filename(data.get("name") or "mod_NewTool.bas")
    code = data.get("code") or ""
    # @ 標籤只可以佔一行，換行會令 VBA 語法出錯
    title = " ".join((data.get("title") or "").split()) or Path(filename).stem
    category = (data.get("category") or "cleaning").strip()
    summary = " ".join((data.get("summary") or "").split())
    tags_raw = " ".join((data.get("tags") or "").split())
    tags = [t.strip() for t in re.split(r"[,，]", tags_raw) if t.strip()]

    vba_cat_ids = {c["id"] for c in VBA_CATEGORIES}
    if category not in vba_cat_ids:
        category = "cleaning"

    # Save draft copy
    draft_path = safe_resolve(VBA_DRAFTS_DIR, filename)
    draft_path.write_text(code, encoding="utf-8")

    # Save to vba_store/store/<category>/
    dest = _unique_path(VBA_STORE_DIR / category, filename)
    vb_name = dest.stem
    final_code = _ensure_vba_header(code, vb_name, title, category, tags)
    for key, value in (("Title", title), ("Category", category), ("Summary", summary), ("Tags", ", ".join(tags))):
        if value:
            final_code = _set_vba_tag(final_code, key, value)
    dest.write_text(final_code, encoding="utf-8")
    rel = dest.resolve().relative_to(BASE_DIR.resolve()).as_posix()
    record_history("VBA", f"發佈 {dest.name}", 0, 0.0, f"發佈至 {rel}")
    return jsonify({"ok": True, "path": rel, "filename": dest.name, "title": title})


# ----- Backup / Restore APIs -----

@app.route("/api/backup/export", methods=["GET"])
def api_backup_export():
    filename = f"Office_Toolbox_backup_{datetime.now():%Y%m%d_%H%M%S}.zip"
    return Response(
        build_backup(),
        mimetype="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.route("/api/backup/restore", methods=["POST"])
def api_backup_restore():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"ok": False, "error": "請選擇備份 ZIP"}), 400
    try:
        result = restore_backup(f.read())
    except BackupError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    record_history("Backup", "還原備份", 0, 0.0, f"還原 {result['restored']} 個檔案")
    return jsonify({"ok": True, **result})


# ----- Package Installer API -----

@app.route("/api/packages/install", methods=["POST"])
def api_packages_install():
    data = request.get_json(silent=True) or {}
    pkg = (data.get("package") or "").strip()
    if not pkg or not re.match(r"^[A-Za-z0-9][A-Za-z0-9._\-\[\]]*$", pkg):
        return jsonify({"ok": False, "error": "套件名稱格式唔正確（只接受英數字、-、_、.）。"}), 400
    t0 = time.perf_counter()
    try:
        proc = subprocess.run(
            [sys.executable, "-m", "pip", "install", pkg],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=180,
        )
        duration = round(time.perf_counter() - t0, 2)
        ok = proc.returncode == 0
        record_history("Pip", f"install {pkg}", proc.returncode, duration, "安裝成功" if ok else "安裝失敗")
        return jsonify(
            {
                "ok": ok,
                "package": pkg,
                "returncode": proc.returncode,
                "duration": duration,
                "stdout": proc.stdout or "",
                "stderr": proc.stderr or "",
            }
        )
    except subprocess.TimeoutExpired:
        return jsonify({"ok": False, "package": pkg, "error": "安裝逾時（超過 180 秒）。"}), 504
    except Exception as e:
        return jsonify({"ok": False, "package": pkg, "error": str(e)}), 500


@app.route("/api/packages/check", methods=["POST"])
def api_packages_check():
    data = request.get_json(silent=True) or {}
    code = data.get("code", "")
    return jsonify(check_code_packages(code))


@app.route("/api/packages/scan-store", methods=["GET"])
def api_packages_scan_store():
    """掃描 Store 內所有 Python 工具，一次過列出缺少嘅 pip 套件。"""
    missing_map: dict[str, list[str]] = {}
    for sp in sorted(STORE_DIR.rglob("*.py")):
        try:
            code = sp.read_text(encoding="utf-8", errors="replace")
        except Exception:
            continue
        chk = check_code_packages(code)
        for pkg in chk["missing"]:
            missing_map.setdefault(pkg, []).append(sp.name)
    items = [{"package": pkg, "used_by": sorted(set(files))} for pkg, files in sorted(missing_map.items())]
    return jsonify({"ok": True, "missing_count": len(items), "missing": items})


@app.route("/api/packages/install-batch", methods=["POST"])
def api_packages_install_batch():
    data = request.get_json(silent=True) or {}
    pkgs = [str(p).strip() for p in (data.get("packages") or []) if str(p).strip()]
    valid = [p for p in pkgs if re.match(r"^[A-Za-z0-9][A-Za-z0-9._\-\[\]]*$", p)]
    if not valid:
        return jsonify({"ok": False, "error": "冇有效嘅套件名稱"}), 400
    t0 = time.perf_counter()
    try:
        proc = subprocess.run(
            [sys.executable, "-m", "pip", "install", *valid],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
        duration = round(time.perf_counter() - t0, 2)
        ok = proc.returncode == 0
        record_history("Pip", f"batch install {', '.join(valid[:3])}", proc.returncode, duration, "批量安裝成功" if ok else "安裝失敗")
        return jsonify(
            {
                "ok": ok,
                "packages": valid,
                "returncode": proc.returncode,
                "duration": duration,
                "stdout": proc.stdout or "",
                "stderr": proc.stderr or "",
            }
        )
    except subprocess.TimeoutExpired:
        return jsonify({"ok": False, "packages": valid, "error": "安裝逾時（超過 300 秒）。"}), 504
    except Exception as e:
        return jsonify({"ok": False, "packages": valid, "error": str(e)}), 500


# ----- Auto-Name / Rename APIs -----

@app.route("/api/suggest-name", methods=["POST"])
def api_suggest_name():
    data = request.get_json(silent=True) or {}
    code = data.get("code", "")
    current_name = data.get("name", "")
    kind = data.get("kind", "auto")
    suggestion = detect_kind_and_suggest(code, current_name=current_name, kind=kind)
    if suggestion["kind"] == "vba":
        # 程式碼註明咗對應邊項建議（covers <ID>），就用建議本身嘅中文標題同說明
        head = "\n".join(code.splitlines()[:40])
        covered = re.search(r"covers?:?\s+([\w-]+(?:\s*,\s*[\w-]+)*)", head, re.I)
        ids = set(re.split(r"\s*,\s*", covered.group(1))) if covered else set()
        idea = next((x for x in read_json(VBA_SUGGEST_PATH, []) if x.get("id") in ids), None) if ids else None
        if idea:
            if "@Title:" not in head:
                suggestion["title"] = idea.get("title") or suggestion["title"]
            if "@Summary:" not in head:
                suggestion["summary"] = idea.get("summary") or suggestion["summary"]
            if "@Category:" not in head and idea.get("category") in {c["id"] for c in VBA_CATEGORIES}:
                suggestion["category"] = idea["category"]
    return jsonify({"ok": True, **suggestion})


@app.route("/api/drafts/rename", methods=["POST"])
def api_drafts_rename():
    data = request.get_json(silent=True) or {}
    old_name = (data.get("old_name") or "").strip()
    new_name = clean_py_filename(data.get("new_name") or "")
    code = data.get("code")
    if not old_name:
        return jsonify({"ok": False, "error": "缺少舊檔名"}), 400
    try:
        old_path = safe_resolve(DRAFTS_DIR, old_name)
        new_path = safe_resolve(DRAFTS_DIR, new_name)
    except ValueError:
        return jsonify({"ok": False, "error": "無效檔名"}), 400

    # Avoid overwriting a different existing draft
    if new_path.exists() and new_path.resolve() != old_path.resolve():
        stem = new_path.stem
        idx = 2
        while (DRAFTS_DIR / f"{stem}_{idx}.py").exists():
            idx += 1
        new_path = DRAFTS_DIR / f"{stem}_{idx}.py"
        new_name = new_path.name

    if code is not None:
        new_path.write_text(code, encoding="utf-8")
        if old_path.exists() and old_path.resolve() != new_path.resolve():
            old_path.unlink()
    elif old_path.exists():
        old_path.rename(new_path)
    else:
        return jsonify({"ok": False, "error": "搵唔到原草稿檔"}), 404

    return jsonify({"ok": True, "old_name": old_name, "new_name": new_name})


# ----- Batch Import APIs (Markdown / multiple .py / .bas files) -----

def _unique_path(folder: Path, filename: str) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    target = safe_resolve(folder, filename)
    if not target.exists():
        return target
    stem, suffix = target.stem, target.suffix
    idx = 2
    while (folder / f"{stem}_{idx}{suffix}").exists():
        idx += 1
    return folder / f"{stem}_{idx}{suffix}"


def _clean_bas_filename(name: str) -> str:
    name = name.strip().replace("\\", "/").split("/")[-1]
    name = re.sub(r"[^a-zA-Z0-9_\-\u4e00-\u9fff.]", "_", name)
    if not name.lower().endswith(".bas"):
        name += ".bas"
    if name == ".bas":
        name = f"mod_Import_{datetime.now().strftime('%Y%m%d_%H%M%S')}.bas"
    return name


def _set_vba_tag(code: str, key: str, value: str) -> str:
    """更新檔頭嘅 @標籤；未有就加喺 @Title 下面。"""
    line = f"' @{key}: {value}"
    updated, n = re.subn(rf"^[ \t]*'[ \t]*@{key}[ \t]*:.*$", lambda _: line, code, count=1, flags=re.I | re.M)
    if n:
        return updated
    return re.sub(r"^([ \t]*'[ \t]*@Title[ \t]*:.*)$", lambda m: f"{m.group(1)}\n{line}", code, count=1, flags=re.I | re.M)


def _ensure_vba_header(code: str, vb_name: str, title: str, category: str, tags: list) -> str:
    lines = []
    if not re.search(r"^\s*Attribute\s+VB_Name\s*=", code, re.I | re.M):
        lines.append(f'Attribute VB_Name = "{vb_name}"')
    if "@Title:" not in code:
        lines.append(f"' @Title: {title}")
    if "@Category:" not in code:
        lines.append(f"' @Category: {category}")
    if "@Tags:" not in code and tags:
        lines.append(f"' @Tags: {', '.join(tags)}")
    if "@Updated:" not in code:
        lines.append(f"' @Updated: {datetime.now().strftime('%Y-%m-%d')}")
    if lines:
        return "\n".join(lines) + "\n" + code
    return code


@app.route("/api/batch-import/parse", methods=["POST"])
def api_batch_parse():
    items = []
    if request.content_type and "multipart/form-data" in request.content_type:
        text = request.form.get("text", "")
        if text.strip():
            items.extend(parse_markdown_batch(text))
        for f in request.files.getlist("files"):
            if not f.filename:
                continue
            raw = f.read().decode("utf-8", errors="replace")
            items.extend(parse_uploaded_file(f.filename, raw))
    else:
        data = request.get_json(silent=True) or {}
        text = data.get("text", "")
        items.extend(parse_markdown_batch(text))

    for i, it in enumerate(items, start=1):
        it["id"] = f"blk_{i}"

    py_ideas = read_json(IDEAS_PATH, [])
    vba_ideas = read_json(VBA_SUGGEST_PATH, [])
    attach_idea_matches(items, py_ideas, vba_ideas)

    py_options = [
        {"id": x.get("id", ""), "title": x.get("title", ""), "status": x.get("status", "todo")}
        for x in py_ideas
        if x.get("id")
    ]
    vba_options = [
        {"id": x.get("id", ""), "title": x.get("title", ""), "status": x.get("status", "todo")}
        for x in vba_ideas
        if x.get("id")
    ]
    return jsonify(
        {
            "ok": True,
            "count": len(items),
            "items": items,
            "py_idea_options": py_options,
            "vba_idea_options": vba_options,
        }
    )


@app.route("/api/batch-import/commit", methods=["POST"])
def api_batch_commit():
    data = request.get_json(silent=True) or {}
    items = data.get("items") or []
    if not items:
        return jsonify({"ok": False, "error": "冇選擇要匯入嘅程式碼"}), 400

    vba_cat_ids = {c["id"] for c in VBA_CATEGORIES}
    tools = read_json(REGISTRY_PATH, [])
    py_ideas = read_json(IDEAS_PATH, [])
    vba_ideas = read_json(VBA_SUGGEST_PATH, [])
    py_ideas_dirty = False
    vba_ideas_dirty = False
    marked_done = []
    saved = []

    for it in items:
        kind = (it.get("kind") or "py").lower()
        code = it.get("code") or ""
        title = (it.get("title") or "").strip()
        target = (it.get("target") or "draft").lower()
        category = (it.get("category") or ("excel" if kind == "py" else "cleaning")).strip()
        matched_idea_id = (it.get("matched_idea_id") or "").strip()
        tags = it.get("tags") or []
        if isinstance(tags, str):
            tags = [t.strip() for t in re.split(r"[,，]", tags) if t.strip()]

        if not code.strip():
            continue

        saved_rel = ""
        if kind == "vba":
            if category not in vba_cat_ids:
                category = "cleaning"
            clean_name = _clean_bas_filename(it.get("filename") or "mod_Imported.bas")
            dest = _unique_path(VBA_STORE_DIR / category, clean_name)
            vb_name = dest.stem
            final_code = _ensure_vba_header(code, vb_name, title or vb_name, category, tags)
            dest.write_text(final_code, encoding="utf-8")
            saved_rel = dest.resolve().relative_to(BASE_DIR.resolve()).as_posix()
            saved.append({"kind": "vba", "target": "store", "path": saved_rel, "title": title or vb_name})
        else:
            if category not in CATEGORY_IDS:
                category = "excel"
            clean_name = clean_py_filename(it.get("filename") or "imported_script.py")
            if target == "store":
                dest = _unique_path(STORE_DIR / category, clean_name)
                dest.write_text(code, encoding="utf-8")
                saved_rel = f"store/{category}/{dest.name}"
                entry = {
                    "id": f"tool_{uuid.uuid4().hex[:6]}",
                    "title": title or dest.stem.replace("_", " "),
                    "category": category,
                    "path": saved_rel,
                    "description": f"由批量匯入加入嘅 Python 腳本（{dest.name}）。",
                    "tags": tags or [category],
                    "dependencies": ["標準庫"],
                    "params": [],
                    "updated_at": datetime.now().strftime("%Y-%m-%d"),
                }
                tools.append(entry)
                saved.append({"kind": "py", "target": "store", "path": saved_rel, "title": entry["title"]})
            else:
                dest = _unique_path(DRAFTS_DIR, clean_name)
                dest.write_text(code, encoding="utf-8")
                saved_rel = f"workspace/drafts/{dest.name}"
                saved.append({"kind": "py", "target": "draft", "path": saved_rel, "title": title or dest.name})

        # Auto-mark matched idea as DONE!
        if matched_idea_id:
            if kind == "vba":
                for idea in vba_ideas:
                    if idea.get("id") == matched_idea_id:
                        idea["status"] = "done"
                        idea["linked_path"] = saved_rel
                        vba_ideas_dirty = True
                        marked_done.append({"kind": "vba", "id": matched_idea_id, "title": idea.get("title", "")})
                        break
            else:
                for idea in py_ideas:
                    if idea.get("id") == matched_idea_id:
                        idea["status"] = "done"
                        idea["linked_path"] = saved_rel
                        py_ideas_dirty = True
                        marked_done.append({"kind": "py", "id": matched_idea_id, "title": idea.get("title", "")})
                        break

    write_json(REGISTRY_PATH, tools)
    if py_ideas_dirty:
        write_json(IDEAS_PATH, py_ideas)
    if vba_ideas_dirty:
        write_json(VBA_SUGGEST_PATH, vba_ideas)
    record_history(
        "BatchImport",
        f"匯入 {len(saved)} 個腳本（完成 {len(marked_done)} 項建議）",
        0,
        0.0,
        ", ".join(s["path"] for s in saved[:3]),
    )
    return jsonify(
        {
            "ok": True,
            "count": len(saved),
            "saved": saved,
            "marked_done": marked_done,
            "marked_done_count": len(marked_done),
        }
    )


# ----- Excel Formula Analyzer & Suggester APIs -----

@app.route("/api/formula/analyze", methods=["POST"])
def api_formula_analyze():
    data = request.get_json(silent=True) or {}
    formula = data.get("formula", "")
    return jsonify(analyze_formula(formula))


@app.route("/api/formula/templates", methods=["GET"])
def api_formula_templates():
    q = request.args.get("q", "").strip()
    return jsonify({"ok": True, "templates": list_formula_templates(q)})


@app.route("/api/formula/autofix", methods=["POST"])
def api_formula_autofix():
    data = request.get_json(silent=True) or {}
    return jsonify(autofix_formula(data.get("formula", ""), data.get("action", "fix_parens")))


SAVED_FORMULAS_PATH = SUGGEST_DIR / "saved_formulas.json"


@app.route("/api/formula/saved", methods=["GET"])
def api_formula_saved_list():
    return jsonify({"ok": True, "saved": read_json(SAVED_FORMULAS_PATH, [])})


@app.route("/api/formula/saved", methods=["POST"])
def api_formula_saved_add():
    data = request.get_json(silent=True) or {}
    title = (data.get("title") or "").strip()
    formula = (data.get("formula") or "").strip()
    if not title or not formula:
        return jsonify({"ok": False, "error": "請填寫標題同公式"}), 400
    items = read_json(SAVED_FORMULAS_PATH, [])
    entry = {
        "id": f"fm_{uuid.uuid4().hex[:6]}",
        "title": title,
        "formula": formula,
        "category": (data.get("category") or "自訂公式").strip(),
        "note": (data.get("note") or "").strip(),
    }
    items.insert(0, entry)
    write_json(SAVED_FORMULAS_PATH, items)
    return jsonify({"ok": True, "item": entry})


@app.route("/api/formula/saved/<fid>", methods=["DELETE"])
def api_formula_saved_delete(fid):
    items = read_json(SAVED_FORMULAS_PATH, [])
    items = [x for x in items if x.get("id") != fid]
    write_json(SAVED_FORMULAS_PATH, items)
    return jsonify({"ok": True})


CHECKBOOK_PATH = SUGGEST_DIR / "excel_formula_checkbook.json"
CHECKBOOK_MD_PATH = BASE_DIR / "EXCEL_FORMULA_CHECKBOOK.md"


@app.route("/api/formula/checkbook", methods=["GET"])
def api_formula_checkbook():
    cat = (request.args.get("category") or "all").strip()
    q = (request.args.get("q") or "").strip().lower()
    items = read_json(CHECKBOOK_PATH, [])
    if cat and cat != "all":
        items = [x for x in items if x.get("category") == cat]
    if q:
        items = [
            x
            for x in items
            if q in x.get("name", "").lower()
            or q in x.get("zh_name", "").lower()
            or q in x.get("syntax", "").lower()
            or q in x.get("zh_desc", "").lower()
            or q in x.get("en_desc", "").lower()
            or q in x.get("example", "").lower()
        ]
    return jsonify({"ok": True, "count": len(items), "items": items})


@app.route("/api/formula/checkbook/download", methods=["GET"])
def api_formula_checkbook_download():
    if not CHECKBOOK_MD_PATH.exists():
        return jsonify({"ok": False, "error": "找不到 EXCEL_FORMULA_CHECKBOOK.md"}), 404
    return send_from_directory(BASE_DIR, CHECKBOOK_MD_PATH.name, as_attachment=True)


WORD_TOOLS_PATH = SUGGEST_DIR / "word_tools.json"


@app.route("/api/word-tools", methods=["GET"])
def api_word_tools():
    """Word 小工具頁；函式程式碼直接由 mod_Word_Helpers.bas 讀取，避免兩份唔同步。"""
    data = read_json(WORD_TOOLS_PATH, {})
    module = next(VBA_STORE_DIR.rglob("mod_Word_Helpers.bas"), None)
    code = module.read_text(encoding="utf-8", errors="replace") if module else ""
    functions = []
    for item in data.get("functions", []):
        found = re.search(
            rf"(?:^'.*\n)*^Public (Sub|Function) {re.escape(item['name'])}\b[\s\S]*?^End \1", code, re.M
        )
        if found:
            functions.append({**item, "kind": found.group(1), "code": found.group(0) + "\n"})
    return jsonify({
        "ok": True,
        "fields": data.get("fields", []),
        "replaces": data.get("replaces", []),
        "shortcuts": data.get("shortcuts", []),
        "functions": functions,
        "module_id": f"{module.parent.name}__{module.stem}" if module else "",
    })


# ----- Usage Stats / Global Search / Combined PY+VBA / Workflows -----

USAGE_STATS_PATH = BASE_DIR / "workspace" / "usage_stats.json"
WORKFLOWS_PATH = BASE_DIR / "workspace" / "workflows.json"


def bump_usage(kind: str, item_id: str):
    if not item_id:
        return
    k = "vba" if kind == "vba" else "py"
    stats = read_json(USAGE_STATS_PATH, {"py": {}, "vba": {}})
    bucket = stats.setdefault(k, {})
    rec = bucket.get(item_id, {"count": 0, "last": ""})
    rec["count"] = int(rec.get("count", 0)) + 1
    rec["last"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    bucket[item_id] = rec
    write_json(USAGE_STATS_PATH, stats)


def load_workflows() -> list[dict]:
    saved = read_json(WORKFLOWS_PATH, None)
    return flows.DEFAULT_WORKFLOWS if saved is None else flows.upgrade_saved(saved)


def _resolve_workflow_steps(wf: dict, tools: list, mods: list) -> dict:
    resolved_steps = []
    for st in wf.get("steps", []):
        kind = st.get("kind", "py")
        sid = st.get("id", "")
        fn = st.get("filename", "")
        matched_id = ""
        title = st.get("label") or sid or fn
        exists = False
        if kind == "py":
            hit = next(
                (t for t in tools if t.get("id") == sid or (fn and Path(t.get("path", "")).name == fn)),
                None,
            )
            if hit:
                matched_id = hit["id"]
                title = hit.get("title") or title
                exists = True
        else:
            hit = next(
                (m for m in mods if m.get("id") == sid or m.get("filename") == fn or m.get("vb_name") == sid),
                None,
            )
            if hit:
                matched_id = hit["id"]
                title = hit.get("title") or title
                exists = True
        resolved_steps.append({**st, "resolved_id": matched_id, "title": title, "exists": exists})
    return {**wf, "steps": resolved_steps}


@app.route("/api/usage/bump", methods=["POST"])
def api_usage_bump():
    data = request.get_json(silent=True) or {}
    bump_usage(data.get("kind", "py"), (data.get("id") or "").strip())
    return jsonify({"ok": True})


@app.route("/api/global-search", methods=["GET"])
def api_global_search():
    q = (request.args.get("q") or "").strip().lower()
    results = []
    stats = read_json(USAGE_STATS_PATH, {"py": {}, "vba": {}})

    # Python tools
    for t in read_json(REGISTRY_PATH, []):
        hay = " ".join([t.get("title", ""), t.get("description", ""), t.get("path", ""), " ".join(t.get("tags", [])), " ".join(t.get("covers_ids", []))]).lower()
        if not q or q in hay:
            cnt = int(stats.get("py", {}).get(t.get("id", ""), {}).get("count", 0))
            results.append({"kind": "py", "id": t["id"], "title": t.get("title", ""), "sub": t.get("path", ""), "badge": "Python", "usage_count": cnt})

    # VBA modules
    for m in list_vba_modules():
        hay = " ".join([m.get("title", ""), m.get("summary", ""), m.get("filename", ""), m.get("macro", ""), m.get("covers", ""), " ".join(m.get("tags", []))]).lower()
        if not q or q in hay:
            cnt = int(stats.get("vba", {}).get(m.get("id", ""), {}).get("count", 0))
            results.append({"kind": "vba", "id": m["id"], "title": m.get("title", ""), "sub": f"{m.get('app','Excel')} · {m.get('filename','')}", "badge": "VBA", "usage_count": cnt})

    # Formulas checkbook
    if q:
        for f in read_json(CHECKBOOK_PATH, []):
            hay = " ".join([f.get("name", ""), f.get("zh_name", ""), f.get("zh_desc", ""), f.get("en_desc", "")]).lower()
            if q in hay:
                results.append({"kind": "formula", "id": f.get("example", ""), "title": f"{f.get('name')} — {f.get('zh_name')}", "sub": f.get("zh_desc", ""), "badge": "Excel 公式", "usage_count": 0})
        for p in read_json(PROMPTS_PATH, []):
            hay = " ".join([p.get("title", ""), p.get("description", "")]).lower()
            if q in hay:
                results.append({"kind": "prompt", "id": p.get("id", ""), "title": p.get("title", ""), "sub": p.get("description", ""), "badge": "AI Prompt", "usage_count": 0})

    # Prioritise most used when query is empty
    if not q:
        results.sort(key=lambda x: (-x["usage_count"], x["title"]))
    return jsonify({"ok": True, "count": len(results), "results": results[:36]})


@app.route("/api/combined", methods=["GET"])
def api_combined_list():
    kind_filter = (request.args.get("kind") or "all").strip().lower()
    q = (request.args.get("q") or "").strip().lower()
    sort_by = (request.args.get("sort") or "default").strip().lower()
    stats = read_json(USAGE_STATS_PATH, {"py": {}, "vba": {}})
    items = []

    if kind_filter in ("all", "py"):
        for t in read_json(REGISTRY_PATH, []):
            hay = " ".join([t.get("title", ""), t.get("description", ""), t.get("path", ""), " ".join(t.get("tags", []))]).lower()
            if q and q not in hay:
                continue
            st = stats.get("py", {}).get(t.get("id", ""), {})
            items.append({
                "kind": "py",
                "id": t["id"],
                "title": t.get("title", ""),
                "desc": t.get("description", ""),
                "category": t.get("category", ""),
                "sub": t.get("path", ""),
                "tags": t.get("tags", []),
                "usage_count": int(st.get("count", 0)),
                "last_used": st.get("last", ""),
            })

    if kind_filter in ("all", "vba"):
        for m in list_vba_modules():
            hay = " ".join([m.get("title", ""), m.get("summary", ""), m.get("filename", ""), m.get("macro", ""), " ".join(m.get("tags", []))]).lower()
            if q and q not in hay:
                continue
            st = stats.get("vba", {}).get(m.get("id", ""), {})
            items.append({
                "kind": "vba",
                "id": m["id"],
                "title": m.get("title", ""),
                "desc": m.get("summary", "") or m.get("filename", ""),
                "category": m.get("category_label", m.get("category", "")),
                "sub": f"{m.get('app','Excel')} · {m.get('path','')}",
                "tags": m.get("tags", []),
                "usage_count": int(st.get("count", 0)),
                "last_used": st.get("last", ""),
            })

    if sort_by == "most_used":
        items.sort(key=lambda x: (-x["usage_count"], x.get("last_used", ""), x.get("title", "")))
    elif sort_by == "recent":
        items.sort(key=lambda x: (x.get("last_used", ""), x["usage_count"]), reverse=True)

    py_total = len(read_json(REGISTRY_PATH, []))
    vba_total = len(list_vba_modules())
    return jsonify({"ok": True, "items": items, "py_total": py_total, "vba_total": vba_total, "total": py_total + vba_total})


def vba_file_list() -> list[dict]:
    """淨係對返模組 ID 用，唔使讀晒 262 個檔嘅內容。"""
    return [{"id": f"{p.parent.name}__{p.stem}", "filename": p.name, "vb_name": p.stem} for p in VBA_STORE_DIR.rglob("*.bas")]


@app.route("/api/workflows", methods=["GET"])
def api_workflows_list():
    uat = request.args.get("group") == "uat"
    tools = read_json(REGISTRY_PATH, [])
    mods = vba_file_list()
    active = flows.active_run()
    return jsonify({
        "ok": True,
        "workflows": [_resolve_workflow_steps(w, tools, mods) for w in (flows.UAT_WORKFLOWS if uat else load_workflows())],
        "active_run": active["id"] if active else "",
    })


@app.route("/api/workflows", methods=["POST"])
def api_workflows_save():
    data = request.get_json(silent=True) or {}
    title = (data.get("title") or "").strip()
    steps = data.get("steps") or []
    if not title or not steps:
        return jsonify({"ok": False, "error": "請輸入流程名稱並加入至少一個步驟"}), 400
    entry = {
        "id": f"wf_{uuid.uuid4().hex[:6]}",
        "title": title,
        "desc": (data.get("desc") or "").strip(),
        "inputs": [],
        "steps": steps,
    }
    write_json(WORKFLOWS_PATH, [entry, *load_workflows()])
    return jsonify({"ok": True, "workflow": entry})


@app.route("/api/workflows/<wf_id>", methods=["DELETE"])
def api_workflows_delete(wf_id):
    write_json(WORKFLOWS_PATH, [w for w in load_workflows() if w.get("id") != wf_id])
    flows.forget_values(wf_id)
    return jsonify({"ok": True})


def find_workflow(wf_id: str):
    wf = next((w for w in [*flows.UAT_WORKFLOWS, *load_workflows()] if w.get("id") == wf_id), None)
    return _resolve_workflow_steps(wf, read_json(REGISTRY_PATH, []), vba_file_list()) if wf else None


def step_tool(step: dict):
    """Python 步驟對應嘅（工具, 腳本路徑）；搵唔到就（None, None）。"""
    tool, script_path, error = find_tool(step.get("resolved_id") or "")
    return (None, None) if error else (tool, script_path)


@app.route("/api/workflows/<wf_id>/form", methods=["GET"])
def api_workflow_form(wf_id):
    """執行視窗要嘅全部欄位，連上次填過嘅值。"""
    wf = find_workflow(wf_id)
    if not wf:
        return jsonify({"ok": False, "error": "搵唔到呢個流程"}), 404
    saved = flows.load_values(wf_id, ACTIVE_PROJECT)
    uat = projects.get_project(ACTIVE_PROJECT).get("uat", {})
    # UAT 頁揀咗嘅檔案優先，否則轉咗新檔之後仍然會用返上次嘅舊檔
    inputs = [{**i, "value": uat.get(i.get("uat") or "") or saved.get("inputs", {}).get(i["key"], "")} for i in wf.get("inputs", [])]
    steps = []
    for no, st in enumerate(wf["steps"], 1):
        item = {k: st.get(k) for k in ("kind", "title", "exists", "resolved_id")} | {"no": no, "optional": bool(st.get("optional")), "params": []}
        old = saved.get("steps", {}).get(str(no), {})
        item["enabled"] = old.get("enabled", True)
        tool, script_path = step_tool(st) if st["kind"] == "py" else (None, None)
        if tool:
            code = script_path.read_text(encoding="utf-8", errors="replace")
            params = extract_py_params(code, tool.get("params"))
            must = required_flags(code, params)
            files = input_flags(script_path.stem)
            must += [s.get("param") for s in (get_spec("py", script_path.stem) or {"sheets": []})["sheets"] if s.get("need") == "must"]
            base = st.get("params", {})
            # 舊紀錄嘅空白唔可以蓋過 UAT 頁嘅欄名對照同輪次
            preset = {**base, **{k: v for k, v in old.get("params", {}).items() if v or base.get(k) not in ("{{map}}", "{{round}}")}}
            item["params"] = [{
                "name": p["name"], "flag": p.get("flag"), "label": p.get("label"), "is_bool": bool(p.get("is_bool")),
                "default": p.get("default") or "", "secret": bool(SECRET_FLAG.search(p["name"])),
                "file": p.get("flag") in files, "required": p.get("flag") in must,
                "value": preset.get(p["name"], p.get("default") or ""),
            } for p in params]
        steps.append(item)
    folders = [p.name for p in sorted(DATA_IN_DIR.iterdir()) if p.is_dir()]
    return jsonify({
        "ok": True, "id": wf_id, "title": wf["title"], "desc": wf.get("desc", ""), "inputs": inputs, "steps": steps,
        "stop_on_error": saved.get("stop_on_error", True), "project": projects.get_project(ACTIVE_PROJECT)["name"],
        "files": [f["name"] for f in list_bucket_files(DATA_IN_DIR)], "folders": folders,
    })


@app.route("/api/workflows/<wf_id>/run", methods=["POST"])
def api_workflow_run(wf_id):
    wf = find_workflow(wf_id)
    if not wf:
        return jsonify({"ok": False, "error": "搵唔到呢個流程"}), 404
    if busy():
        return jsonify({"ok": False, "error": "有工具執行緊，請等佢完成"}), 409
    data = request.get_json(silent=True) or {}
    given = {k: str(v or "").strip() for k, v in (data.get("inputs") or {}).items()}
    user_inputs = {i["key"]: given.get(i["key"], "") for i in wf.get("inputs", [])}
    project = projects.get_project(ACTIVE_PROJECT)
    inputs = {
        **user_inputs, "data_in": str(DATA_IN_DIR), "data_out": str(DATA_OUT_DIR),
        "project": project["name"] if ACTIVE_PROJECT != projects.DEFAULT_ID else "UAT",
        "map": project.get("uat", {}).get("map", ""), "round": project.get("uat", {}).get("round", ""),
    }
    stop_on_error = bool(data.get("stop_on_error", True))
    problems, steps, remember = [], [], {}

    def problem(where, message, **more):
        problems.append({"where": where, "message": message, **more})

    for i in wf.get("inputs", []):
        if i.get("required") and not user_inputs[i["key"]]:
            problem("共用檔案", f"未填：{i['label']}", input=i["key"])
    for no, st in enumerate(wf["steps"], 1):
        row = {"no": no, "title": st["title"], "kind": st["kind"], "enabled": True}
        steps.append(row)
        if st["kind"] == "vba":
            continue
        sent = (data.get("steps") or {}).get(str(no), {})
        values = {k: str(v or "").strip() for k, v in (sent.get("params") or {}).items()}
        remember[str(no)] = {"enabled": bool(sent.get("enabled", True)), "params": {k: v for k, v in values.items() if not SECRET_FLAG.search(k)}}
        params = {**st.get("params", {}), **values}
        if not sent.get("enabled", True):
            row.update(enabled=False, note="你揀咗略過")
            continue
        blank = flows.empty_inputs(params, user_inputs) if st.get("optional") else []
        if blank:
            labels = {i["key"]: i["label"].split("（")[0] for i in wf.get("inputs", [])}
            row.update(enabled=False, note=f"冇填{'、'.join(dict.fromkeys(labels[k] for k in blank))}，已略過")
            continue
        tool, script_path = step_tool(st)
        if not tool:
            problem(f"第 {no} 步 {st['title']}", "搵唔到呢個工具，可能已經移除")
            continue
        row.update(tool=(tool, script_path), params=params)
        preview, linked = {}, []
        flags = {p["name"]: p.get("flag") for p in extract_py_params(script_path.read_text(encoding="utf-8", errors="replace"), tool.get("params"))}
        for name, value in params.items():
            preview[name], wait = flows.preview_ref(value, inputs)
            if wait:
                linked.append(flags.get(name))
        if params.get("map") == "{{map}}":  # 對照係成個項目共用；呢步啲檔案冇嘅欄就唔好傳
            code, files = script_path.read_text(encoding="utf-8", errors="replace"), input_flags(script_path.stem)
            paths = [Path(resolve_input_arg(f, str(preview[n]), DATA_IN_DIR, code, files)) for n, f in flags.items() if f in files and preview.get(n)]
            params["map"] = preview["map"] = usable_map(inputs["map"], paths, get_spec("py", script_path.stem))
        for item in check_tool_inputs(tool, script_path, preview, linked=linked)["items"]:
            asked = flows.empty_inputs({"x": params.get(item["name"])}, user_inputs)  # 上面「共用檔案」已經講咗未填
            told = item["message"].startswith("搵唔到") and any(p["message"].endswith(item["message"]) for p in problems)
            if item["status"] == "error" and not asked and not told:
                problem(f"第 {no} 步 {st['title']}", f"{item['param']}：{item['message']}")
    if not any(r["enabled"] for r in steps if r["kind"] == "py"):
        return jsonify({"ok": False, "error": "冇步驟可以執行：請至少填一個檔案，或者剔返一個步驟"}), 400
    flows.save_values(wf_id, ACTIVE_PROJECT, {"inputs": user_inputs, "steps": remember, "stop_on_error": stop_on_error})
    if problems and not data.get("force"):
        return jsonify({"ok": False, "problems": problems})

    def execute(tool_and_path, params, run_id):
        return execute_tool(*tool_and_path, params, run_id=run_id)

    def on_done(run):
        seconds = sum(s["duration"] for s in run["steps"])
        record_history("流程", wf["title"], 0 if run["status"] == "done" else 1, seconds, run["message"], target_id=wf_id)

    try:
        run = flows.start(wf, steps, inputs, stop_on_error, execute, on_done)
    except RuntimeError as e:
        return jsonify({"ok": False, "error": str(e)}), 409
    return jsonify({"ok": True, "run": flows.public_state(run)})


@app.route("/api/workflow-runs/<run_id>", methods=["GET"])
def api_workflow_run_state(run_id):
    run = flows.RUNS.get(run_id)
    if not run:
        return jsonify({"ok": False, "error": "搵唔到呢次執行（可能重開過程式）"}), 404
    state = flows.public_state(run)
    for s in state["steps"]:
        live = LIVE_RUNS.get(s["run_id"]) if s["status"] == "running" else None
        if live:
            s.update(stdout="".join(live["lines"])[-20000:], command=live["details"]["command"], duration=round(time.perf_counter() - live["t0"], 1))
    return jsonify({"ok": True, "run": state})


@app.route("/api/workflow-runs/<run_id>/cancel", methods=["POST"])
def api_workflow_cancel(run_id):
    run = flows.RUNS.get(run_id)
    if not run:
        return jsonify({"ok": False, "error": "搵唔到呢次執行"}), 404
    run["cancel"] = True
    return jsonify({"ok": True})


# ----- UAT Toolbox -----

UAT_STAGES = [
    ("計劃與個案", "📋"), ("測試資料", "🧫"), ("執行與證據", "📸"), ("缺陷 Defect", "🐞"),
    ("數據遷移與對數", "🔀"), ("報表與介面", "📊"), ("權限與控制", "🔐"), ("匯報與簽收", "✍️"),
]


@app.route("/api/uat/toolbox", methods=["GET"])
def api_uat_toolbox():
    """按 8 個階段列出 UAT 工具（Python + VBA）；階段來自建議清單嘅 topic，之後新加嘅睇標籤。"""
    names = [n for n, _ in UAT_STAGES]
    topic = {}
    for path in (IDEAS_PATH, VBA_SUGGEST_PATH):
        for i in read_json(path, []):
            t = str(i.get("topic") or "")
            if t.startswith("UAT・"):
                topic[i.get("id")] = t[4:]
    other = "其他 UAT"

    def stage(ids, tags):
        hit = next((topic[i] for i in ids if topic.get(i) in names), None)
        return hit or next((n for n in names if n in tags), other)

    items = []
    for t in read_json(REGISTRY_PATH, []):
        ids = t.get("covers_ids") or []
        tags = [str(x) for x in t.get("tags", [])]
        if any(i in topic for i in ids) or "uat" in {x.lower() for x in tags}:
            items.append({"kind": "py", "id": t["id"], "title": t["title"], "desc": t.get("description", ""), "stage": stage(ids, tags)})
    for m in list_vba_modules(category="uat"):
        ids = [x.strip() for x in str(m.get("covers") or "").split(",")]
        items.append({"kind": "vba", "id": m["id"], "title": m["title"], "desc": m.get("summary", ""), "stage": stage(ids, m.get("tags", []))})
    stages = [{"id": n, "icon": icon} for n, icon in UAT_STAGES]
    if any(i["stage"] == other for i in items):
        stages.append({"id": other, "icon": "🧩"})
    for s in stages:
        s["py"] = sum(i["stage"] == s["id"] and i["kind"] == "py" for i in items)
        s["vba"] = sum(i["stage"] == s["id"] and i["kind"] == "vba" for i in items)
    return jsonify({"ok": True, "stages": stages, "items": items})


def _uat_path(value: str) -> Path | None:
    if not value:
        return None
    for base in (DATA_IN_DIR, DATA_OUT_DIR):
        if (base / value).exists():
            return base / value
    return DATA_IN_DIR / value


@app.route("/api/uat/status", methods=["GET", "POST"])
def api_uat_status():
    """UAT 項目主頁：POST 會先儲存檔案設定。"""
    if request.method == "POST":
        uat = projects.save_uat(ACTIVE_PROJECT, request.get_json(silent=True) or {})
    else:
        uat = projects.get_project(ACTIVE_PROJECT).get("uat", {})
    state = uat_dashboard.build(
        _uat_path(uat.get("cases", "")), _uat_path(uat.get("defects", "")), _uat_path(uat.get("evidence", "")), uat.get("map", ""), uat.get("round", "")
    )
    folders = [p.name for p in sorted(DATA_IN_DIR.iterdir()) if p.is_dir()]
    outputs = [f["name"] for f in list_bucket_files(DATA_OUT_DIR) if f["name"].lower().endswith((".xlsx", ".xlsm", ".csv"))]
    return jsonify({
        "ok": True, "project": projects.get_project(ACTIVE_PROJECT)["name"], "config": uat, "status": state,
        "files": [f["name"] for f in list_bucket_files(DATA_IN_DIR)], "outputs": outputs, "folders": folders,
    })


if __name__ == "__main__":
    auto_reload = bool(CONFIG.get("auto_reload", False))
    print(f"啟動 {CONFIG['app_name']} -> http://{CONFIG['host']}:{CONFIG['port']} (auto_reload={auto_reload})")
    app.run(host=CONFIG["host"], port=CONFIG["port"], debug=False, use_reloader=auto_reload)
