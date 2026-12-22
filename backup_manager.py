"""工具庫 ZIP 備份 / 還原。只包工具、VBA、Prompt、草稿同收藏；唔包 data_in / data_out 或本機設定。"""
import io
import json
import zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath

from json_store import read_json, write_json

BASE_DIR = Path(__file__).resolve().parent
MANIFEST = "backup_manifest.json"
FORMAT = "pve-toolbox-backup"
ROOTS = (
    "store",
    "suggest",
    "vba_store/store",
    "vba_store/docs",
    "vba_store/suggest",
    "vba_store/workspace",
    "workspace/drafts",
)
SINGLE_FILES = ("favorites.json",)
ALLOWED_EXT = {".py", ".bas", ".cls", ".frm", ".md", ".json"}
MAX_FILES = 5000
MAX_TOTAL = 200 * 1024 * 1024


class BackupError(ValueError):
    pass


def _allowed(name: str) -> bool:
    if "\\" in name or ":" in name or "\x00" in name:
        return False
    p = PurePosixPath(name)
    if p.is_absolute() or p.as_posix() != name or ".." in p.parts:
        return False
    if name in SINGLE_FILES:
        return True
    return p.suffix.lower() in ALLOWED_EXT and any(name.startswith(r + "/") for r in ROOTS)


def build_backup() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        names = [n for n in SINGLE_FILES if (BASE_DIR / n).is_file()]
        for root in ROOTS:
            for p in sorted((BASE_DIR / root).rglob("*")):
                rel = p.relative_to(BASE_DIR).as_posix()
                if p.is_file() and _allowed(rel):
                    names.append(rel)
        for name in names:
            zf.write(BASE_DIR / name, name)
        zf.writestr(
            MANIFEST,
            json.dumps(
                {"format": FORMAT, "version": 1, "created": datetime.now().isoformat(timespec="seconds"), "files": len(names)},
                ensure_ascii=False,
            ),
        )
    return buf.getvalue()


def _merge(name: str, current, incoming):
    """合併清單：相同項目以 ZIP 為準，只存在於本機嘅項目保留。"""
    if name == "favorites.json":
        if not isinstance(incoming, dict):
            raise BackupError("favorites.json 格式唔正確")
        current = current if isinstance(current, dict) else {}
        return {k: list(dict.fromkeys([*current.get(k, []), *incoming.get(k, [])])) for k in ("py", "vba")}
    if not isinstance(incoming, list):
        return incoming
    if not isinstance(current, list):
        return incoming
    both = [*current, *incoming]
    if not all(isinstance(x, dict) and x.get("id") for x in both):
        return incoming
    ids = {x["id"] for x in incoming}
    paths = {x["path"] for x in incoming if x.get("path")}
    return [*incoming, *[x for x in current if x["id"] not in ids and x.get("path") not in paths]]


def _validate_registry(items) -> None:
    if not isinstance(items, list):
        raise BackupError("store/registry.json 格式唔正確")
    for t in items:
        path = t.get("path") if isinstance(t, dict) else None
        if not isinstance(path, str) or not path.startswith("store/") or not _allowed(path) or not path.endswith(".py"):
            raise BackupError("store/registry.json 入面有無效嘅工具路徑")


def restore_backup(raw: bytes) -> dict:
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
    except zipfile.BadZipFile as e:
        raise BackupError("呢個唔係有效嘅 ZIP 檔") from e

    # 先驗證全部內容，之後先開始寫入
    files: dict[str, bytes] = {}
    with zf:
        infos = [i for i in zf.infolist() if not i.is_dir()]
        if len(infos) > MAX_FILES or sum(i.file_size for i in infos) > MAX_TOTAL:
            raise BackupError("備份檔太大")
        try:
            manifest = json.loads(zf.read(MANIFEST))
        except (KeyError, ValueError) as e:
            raise BackupError("呢個唔係 Office Toolbox 備份檔") from e
        if not isinstance(manifest, dict) or manifest.get("format") != FORMAT or manifest.get("version") != 1:
            raise BackupError("唔支援呢個備份格式")
        for info in infos:
            if info.filename == MANIFEST:
                continue
            if not _allowed(info.filename):
                raise BackupError(f"備份檔含有唔允許嘅路徑：{info.filename}")
            try:
                files[info.filename] = zf.read(info)
            except (zipfile.BadZipFile, RuntimeError) as e:
                raise BackupError(f"備份檔損壞：{info.filename}") from e

    merged = {}
    for name, data in files.items():
        if not name.endswith(".json"):
            continue
        try:
            incoming = json.loads(data.decode("utf-8-sig"))
        except ValueError as e:
            raise BackupError(f"備份檔內嘅 {name} 已損壞") from e
        if name == "store/registry.json":
            _validate_registry(incoming)
        merged[name] = _merge(name, read_json(BASE_DIR / name, None), incoming)

    safety_dir = BASE_DIR / "workspace" / "backups"
    safety_dir.mkdir(parents=True, exist_ok=True)
    safety = safety_dir / f"before_restore_{datetime.now():%Y%m%d_%H%M%S_%f}.zip"
    safety.write_bytes(build_backup())

    for name, data in files.items():
        if name not in merged:
            target = BASE_DIR / name
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
    for name, data in merged.items():  # 清單最後先寫，確保指向嘅檔案已存在
        write_json(BASE_DIR / name, data)
    return {"restored": len(files), "safety_backup": safety.relative_to(BASE_DIR).as_posix()}
