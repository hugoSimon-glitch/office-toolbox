"""執行前檢查輸入檔（工作表、欄名），同埋產生有齊欄名嘅空白範本。規則全部來自 tool_specs.json。

檢查只係提示：有問題介面會列出，但用戶仍然可以照樣執行。
"""
import csv
import difflib
import io
import re
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

EXCEL_EXT = {".xlsx", ".xlsm"}
TEXT_EXT = {".csv", ".txt"}
SCAN_ROWS = 12  # 標題未必喺第 1 列，最多睇幾多列
MAX_FOLDER_FILES = 20
PLACEHOLDER = re.compile(r"^（")


class UnreadableFile(Exception):
    pass


def _text(v) -> str:
    return "" if v is None else str(v).strip()


def _read_book(path: Path) -> dict[str, list[list[str]]]:
    """每張工作表頭幾列。"""
    ext = path.suffix.lower()
    if ext in TEXT_EXT:
        for enc in ("utf-8-sig", "cp950", "gb18030"):
            try:
                with path.open(encoding=enc, newline="") as f:
                    rows = [[_text(c) for c in row] for _, row in zip(range(SCAN_ROWS), csv.reader(f))]
                return {path.stem: rows}
            except UnicodeDecodeError:
                continue
            except csv.Error as e:
                raise UnreadableFile(f"CSV 格式有問題（{e}）") from e
        raise UnreadableFile("讀唔到文字編碼，請另存為 UTF-8 CSV")
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError as e:
        raise UnreadableFile("檔案開唔到，可能喺 Excel 開緊") from e
    except Exception as e:
        raise UnreadableFile("開唔到呢個 Excel，可能有密碼、已損壞，或者其實唔係 .xlsx") from e
    try:
        out = {}
        for ws in wb.worksheets:
            if hasattr(ws, "reset_dimensions"):
                ws.reset_dimensions()  # 部分系統匯出檔寫錯範圍
            out[ws.title] = [[_text(c) for c in row] for row in ws.iter_rows(max_row=SCAN_ROWS, values_only=True)]
        return out
    finally:
        wb.close()


def parse_map(text: str) -> dict[str, str]:
    """同工具嘅 --map 一樣：Case ID=個案號碼;Status=結果"""
    return dict(x.split("=", 1) for x in (text or "").split(";") if "=" in x)


def usable_map(text: str, paths: list[Path], spec: dict | None = None) -> str:
    """淨係留返呢步啱用嘅對照。工具會將同一份對照用喺全部輸入檔，所以：
    冇檔案有嗰欄就唔傳；另一個檔案已經用緊標準欄名（例如缺陷表嘅 Title），亦唔傳。"""
    names = {f["name"]: {f["name"], *f.get("aliases", [])} for s in (spec or {}).get("sheets", []) for f in s.get("fields", [])}
    files = []
    for p in paths:
        if p.is_file() and p.suffix.lower() in EXCEL_EXT | TEXT_EXT:
            try:
                files.append({c.casefold() for rows in _read_book(p).values() for row in rows for c in row if c})
            except UnreadableFile:
                return text  # 讀唔到就照傳，由檢查報錯

    def fits(name, col):
        standard = {x.casefold() for x in names.get(name, {name})}
        return any(col in f for f in files) and not any(f & standard and col not in f for f in files)

    return ";".join(f"{k}={v}" for k, v in parse_map(text).items() if fits(k, v.strip().casefold()))


def required_flags(code: str, params: list[dict]) -> list[str]:
    """程式碼入面標明必填嘅參數。"""
    out = []
    for p in params:
        flag = p.get("flag") or ""
        if flag and re.search(rf"""["']{re.escape(flag)}["'][^\n]*(?:required=True|（必填）)""", code):
            out.append(flag)
    return out


class Checker:
    def __init__(self, spec: dict, params: list[dict], values: dict, code: str, resolve, linked=()):
        self.spec = spec or {"sheets": []}
        self.params = {p["flag"]: p for p in params if p.get("flag")}
        self.values = values
        self.code = code
        self.resolve = resolve  # (flag, value) -> 實際路徑
        self.linked = set(linked)  # 由上一步輸出提供，執行前未有檔案
        self.uses_map = "填 --map" in self.spec.get("remap", "") and "--map" in self.params
        self.map = parse_map(self.value("--map")) if self.uses_map else {}
        self.books: dict[Path, dict] = {}

    def value(self, flag: str) -> str:
        p = self.params.get(flag)
        return _text(self.values.get(p["name"], p.get("default", ""))) if p else ""

    def book(self, path: Path) -> dict:
        if path not in self.books:
            self.books[path] = _read_book(path)
        return self.books[path]

    # ---- 欄位
    def _waived(self, sheet: dict) -> set[str]:
        """說明寫「填 --amount-col，唔使 Debit、Credit」：填咗就唔再要求嗰啲欄。"""
        m = re.search(r"填\s*((?:--[\w-]+[、，]?\s*)+)，?\s*唔使\s*([^；。]+)", sheet.get("note", ""))
        if m and all(self.value(f) for f in re.findall(r"--[\w-]+", m.group(1))):
            return {x.strip() for x in m.group(2).split("、")}
        return set()

    def _accepted(self, f: dict):
        """回傳（認得嘅欄名, 係咪一定要有, 點樣改欄名）。None = 唔使檢查。"""
        name, option = f["name"], f.get("option")
        if option in self.params:
            chosen, default = self.value(option), _text(self.params[option].get("default"))
            if not chosen:
                if PLACEHOLDER.match(name) or not f["required"]:
                    return None
                chosen = name
            custom = chosen != default and bool(chosen)
            return [chosen], f["required"] or custom, {"mode": "option", "param": self.params[option]["name"]}
        if PLACEHOLDER.match(name):
            return None
        if name in self.map:
            return [self.map[name]], True, {"mode": "map"}
        return [name, *f.get("aliases", [])], f["required"], {"mode": "map"} if self.uses_map else None

    @staticmethod
    def _each(value: str) -> list[str]:
        return [x.strip() for x in re.split(r"[,;，、]", value) if x.strip()]

    def _hits(self, options, headers) -> bool:
        if self.uses_map:  # 呢批工具唔分大小寫
            return bool({o.strip().casefold() for o in options} & {h.casefold() for h in headers})
        if any(o.strip() == h for o in options for h in headers):
            return True
        parts = self._each(options[0]) if len(options) == 1 else []  # 欄名參數可以一次填幾欄：A,B
        return len(parts) > 1 and all(x in headers for x in parts)

    def _columns(self, sheet: dict, rows: list[list[str]]) -> dict:
        fields = sheet.get("fields", [])
        waived = self._waived(sheet)
        try:
            header_at = max(0, int(self.value("--header-row") or 1) - 1)
        except ValueError:
            header_at = 0
        headers = [h for h in (rows[header_at] if len(rows) > header_at else []) if h]
        wanted, positions = [], []
        for f in fields:
            if f["name"] in waived:
                continue
            if f.get("col"):
                if f["required"]:
                    positions.append(f)
                continue
            acc = self._accepted(f)
            if acc:
                wanted.append((f, *acc))
        used = {h for _, opts, _, _ in wanted for h in headers if self._hits(opts, [h])}
        free = [h for h in headers if h not in used]
        missing = []
        for f, opts, must, fix in wanted:
            if not must or self._hits(opts, headers):
                continue
            pool = {h.casefold(): h for h in free}
            words = [f["name"], *f.get("aliases", [])]
            guess = next((pool[g] for w in words for g in difflib.get_close_matches(w.casefold(), pool, 1, 0.6)), "")
            guess = guess or next((h for w in words for h in free if len(w) > 1 and (w.casefold() in h.casefold() or h.casefold() in w.casefold())), "")
            missing.append({
                "name": f["name"],
                "looked_for": next((x for x in self._each(opts[0]) if x not in headers), opts[0]) if fix and fix["mode"] == "option" else opts[0],
                "remapped": opts[0] != f["name"],
                "guess": guess,
                "fix": fix,
            })
        width = max((i + 1 for r in rows for i, c in enumerate(r) if c), default=0)
        short = [f"{f['col']} 欄 {f['name']}" for f in positions if column_index_from_string(f["col"]) > width]
        header_hint = 0
        if missing and wanted:
            need = [opts for _, opts, must, _ in wanted if must]
            for i, row in enumerate(rows):
                if i != header_at and need and all(self._hits(o, [c for c in row if c]) for o in need):
                    header_hint = i + 1
                    break
        return {"headers": headers, "missing": missing, "short": short, "header_hint": header_hint, "empty": not any(any(r) for r in rows)}

    def _sheets_of(self, sheet: dict, book: dict):
        """回傳（要檢查嘅工作表, 錯誤）。"""
        names = list(book)
        if not names:
            return [], "檔案入面冇工作表"
        if sheet["kind"] == "named":
            if PLACEHOLDER.match(sheet["sheet"]):
                return (names, "") if sheet.get("fields") else ([], "")
            want = sheet["sheet"]
            m = re.search(r"工作表名用 (--[\w-]+) 改", sheet.get("note", ""))
            if m:
                want = self.value(m.group(1)) or want
            return ([want], "") if want in book else ([], f"冇工作表「{want}」，現有：{'、'.join(names)}")
        if "--sheet 指定" in sheet["sheet"] and self.value("--sheet"):
            want = self.value("--sheet")
            return ([want], "") if want in book else ([], f"冇工作表「{want}」，現有：{'、'.join(names)}")
        return [names[0]], ""

    def _check_file(self, sheet: dict, path: Path, item: dict) -> None:
        if path.suffix.lower() not in EXCEL_EXT | TEXT_EXT or (not sheet.get("fields") and sheet["kind"] != "named"):
            return
        try:
            book = self.book(path)
        except UnreadableFile as e:
            item.update(status="error", message=str(e))
            return
        targets, err = self._sheets_of(sheet, book)
        if err:
            item.update(status="error", message=err)
            return
        for name in targets:
            res = self._columns(sheet, book[name])
            if res["empty"]:
                item.update(status="error", message=f"工作表「{name}」係空白")
            elif res["missing"] or res["short"]:
                parts = [m["name"] + (f"（搵緊「{m['looked_for']}」）" if m["remapped"] else "") for m in res["missing"]] + res["short"]
                msg = f"工作表「{name}」欠缺：{'、'.join(parts)}"
                if res["header_hint"]:
                    msg += f"。標題似乎喺第 {res['header_hint']} 列，請刪走上面嘅列" + (
                        "，或者將 --header-row 改做呢個數" if "--header-row" in self.params else "")
                item.update(status="error", message=msg, missing=res["missing"], headers=res["headers"])
            else:
                continue
            return

    def run(self) -> dict:
        if "add_subparsers" in self.code:  # 分幾個子指令嘅工具，每個要求唔同，唔好亂估
            return {"ok": True, "items": [], "map_param": ""}
        items, seen = [], set()
        either_ok = any(s.get("need") == "either" and self.value(s.get("param") or "") for s in self.spec["sheets"])
        for s in self.spec["sheets"]:
            flag = s.get("param")
            if s["kind"] == "none" or not flag or flag not in self.params or s.get("auto"):
                continue
            if s.get("unless") and self.value(s["unless"]):  # 例如清單喺另一個檔案
                continue
            seen.add(flag)
            item = {"param": flag, "name": self.params[flag]["name"], "sheet": s["sheet"], "file": "", "status": "ok", "message": "", "missing": [], "headers": []}
            items.append(item)
            if flag in self.linked:
                item.update(status="linked", message="由上一步輸出提供")
                continue
            value = self.value(flag)
            if not value:
                if s.get("need") == "must":
                    item.update(status="error", message="未揀檔案")
                elif s.get("need") == "either" and not either_ok:  # 另一個來源可能係網址等，唔可以當錯
                    item.update(status="warn", message="未揀檔案；如果已經填咗其他來源（例如網址、資料夾）就唔使理")
                else:
                    items.pop()
                continue
            item["file"] = value
            path = Path(self.resolve(flag, value))
            parts = [Path(self.resolve(flag, x.strip())) for x in re.split(r"[,;；，\n]", value) if x.strip()]
            if path.is_file():
                self._check_file(s, path, item)
            elif path.is_dir():
                found = path.rglob("*") if s.get("recursive") else path.iterdir()  # 要同工具本身讀法一樣
                files = sorted(p for p in found if p.is_file() and p.suffix.lower() in EXCEL_EXT | TEXT_EXT and not p.name.startswith("~$"))
                if s["kind"] == "folder" and s.get("fields"):
                    if not files:
                        item.update(status="error", message="資料夾入面冇 Excel / CSV")
                    for p in files[:MAX_FOLDER_FILES]:
                        self._check_file(s, p, item)
                        if item["status"] == "error":
                            item["message"] = f"{p.relative_to(path).as_posix()}：{item['message']}"
                            break
            elif len(parts) > 1 and all(p.exists() for p in parts):
                for p in parts:
                    if p.is_file() and item["status"] != "error":
                        self._check_file(s, p, item)
            elif re.search(r"[*?]", value) or re.match(r"https?://", value):
                item.update(status="warn", message="唔係單一檔案，冇預先檢查")
            else:
                item.update(status="error", message=f"搵唔到「{value}」，請先放入輸入夾")
        for flag in required_flags(self.code, list(self.params.values())):
            if flag not in seen and flag not in self.linked and not self.value(flag):
                items.append({"param": flag, "name": self.params[flag]["name"], "sheet": "", "file": "", "status": "error", "message": "未填（必填）", "missing": [], "headers": []})
        return {"ok": not any(i["status"] == "error" for i in items), "items": items, "map_param": self.params["--map"]["name"] if self.uses_map else ""}


# ---------- 空白範本 ----------

HEAD_MUST = PatternFill("solid", fgColor="BDD7EE")
HEAD_OPT = PatternFill("solid", fgColor="EDEDED")


def _sample_sheets(spec: dict) -> list[dict]:
    return [s for s in (spec or {}).get("sheets", []) if not s.get("auto") and any(not PLACEHOLDER.match(f["name"]) for f in s.get("fields", []))]


def has_sample(spec: dict) -> bool:
    return bool(_sample_sheets(spec))


def _headers(sheet: dict) -> list[tuple[int, dict]]:
    out, nxt = [], 1
    for f in sheet["fields"]:
        if PLACEHOLDER.match(f["name"]):
            continue
        col = column_index_from_string(f["col"]) if f.get("col") else nxt
        out.append((col, f))
        nxt = max(nxt, col) + 1
    return out


def _workbook(sheets: list[dict]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    active = None
    for s in sheets:
        title = s["sheet"]
        if s["kind"] != "named" or PLACEHOLDER.match(title):
            title = "範例" if s["kind"] == "named" else "資料"
        title = re.sub(r"[\\/*?:\[\]]", "-", title)[:31]
        ws = wb[title] if title in wb.sheetnames else wb.create_sheet(title)
        if s["kind"] == "active":
            active = ws
        for col, f in _headers(s):
            c = ws.cell(1, col, f["name"])
            c.font = Font(bold=True)
            c.fill = HEAD_MUST if f["required"] else HEAD_OPT
            note = "必填" if f["required"] else "可選"
            if f.get("aliases"):
                note += "；亦認得：" + "、".join(f["aliases"])
            c.comment = Comment(note, "Office Toolbox")
            ws.column_dimensions[get_column_letter(col)].width = max(12, sum(2 if ord(ch) > 255 else 1 for ch in f["name"]) + 4)
        ws.freeze_panes = "A2"
    if active is not None:
        wb.active = active
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _csv(sheet: dict) -> bytes:
    cells = {col: f["name"] for col, f in _headers(sheet)}
    buf = io.StringIO()
    csv.writer(buf).writerow([cells.get(i, "") for i in range(1, max(cells) + 1)])
    return buf.getvalue().encode("utf-8-sig")


def build_samples(spec: dict, stem: str, code: str = "", one_book: bool = False) -> list[dict]:
    """每個輸入參數一個檔；VBA（one_book）就所有工作表放埋一個活頁簿。"""
    groups: dict[str, list[dict]] = {}
    for s in _sample_sheets(spec):
        groups.setdefault("" if one_book else s.get("param") or "", []).append(s)
    csv_only = bool(code) and not re.search(r"\.xls|read_excel|ExcelFile|openpyxl", code)
    out = []
    for flag, sheets in groups.items():
        suffix = flag.lstrip("-").replace("-", "_")
        name = "_".join(x for x in (stem, suffix, "範本") if x)
        as_csv = csv_only or flag == "--csv"
        data = _csv(sheets[0]) if as_csv else _workbook(sheets)
        out.append({"flag": flag, "kind": sheets[0]["kind"], "filename": f"{name}.{'csv' if as_csv else 'xlsx'}", "data": data})
    return out


def zip_samples(samples: list[dict]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for s in samples:
            zf.writestr(s["filename"], s["data"])
    return buf.getvalue()
