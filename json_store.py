"""JSON 資料檔安全讀寫：寫入唔會留低半份檔案，覆寫前自動備份，損壞時報錯而唔會當成空白。"""
import json
import os
import shutil
import tempfile
import threading
import time
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
JSON_BACKUP_DIR = BASE_DIR / "workspace" / "backups" / "json"
KEEP_BACKUPS = 10
NO_BACKUP_NAMES = {"run_history.json", "param_presets.json"}  # 經常改動、唔重要嘅紀錄
_LOCK = threading.RLock()


class JsonDataError(RuntimeError):
    """JSON 檔存在但讀唔到；呼叫者唔應該用空白資料覆寫佢。"""


def read_json(path: Path, default):
    path = Path(path)
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as e:
        raise JsonDataError(
            f"資料檔 {path.name} 讀取失敗或已損壞（{e}）。為免覆寫資料，操作已停止。"
            f"可以從 {JSON_BACKUP_DIR} 揀返最近嘅備份還原。"
        ) from e


def _backup_prefix(path: Path) -> str:
    try:
        rel = path.resolve().relative_to(BASE_DIR)
    except ValueError:
        rel = Path(path.name)
    return "__".join(rel.parts)


def _backup_existing(path: Path) -> None:
    JSON_BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    prefix = _backup_prefix(path)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    shutil.copy2(path, JSON_BACKUP_DIR / f"{prefix}.{stamp}.bak")
    for old in sorted(JSON_BACKUP_DIR.glob(f"{prefix}.*.bak"))[:-KEEP_BACKUPS]:
        old.unlink(missing_ok=True)


def _replace(src: str, dst: Path) -> None:
    # Windows 上防毒軟件或另一個讀取者可能短暫鎖住檔案
    for attempt in range(10):
        try:
            os.replace(src, dst)
            return
        except PermissionError:
            if attempt == 9:
                raise
            time.sleep(0.05)


def write_json(path: Path, data) -> None:
    path = Path(path)
    text = json.dumps(data, ensure_ascii=False, indent=2)
    with _LOCK:
        path.parent.mkdir(parents=True, exist_ok=True)
        if path.exists():
            current = read_json(path, None)  # 現有檔案損壞就會報錯，唔會覆寫
            if path.name not in NO_BACKUP_NAMES and current != data:
                _backup_existing(path)
        fd, tmp = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=path.parent)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(text)
                f.flush()
                os.fsync(f.fileno())
            _replace(tmp, path)
        except BaseException:
            Path(tmp).unlink(missing_ok=True)
            raise
