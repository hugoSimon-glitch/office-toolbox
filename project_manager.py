"""項目 / 期間資料夾：每個項目有自己嘅 data_in / data_out，互不相混。

資料放喺 workspace/projects/（唔會上傳 GitHub，亦唔會包入備份 ZIP）：
    projects.json              項目清單同每個項目嘅 UAT 設定
    <項目名>/data_in、data_out  項目檔案
「預設」項目用返系統設定嗰對資料夾。
"""
import re
from datetime import datetime
from pathlib import Path

from json_store import JsonDataError, read_json, write_json

BASE_DIR = Path(__file__).resolve().parent
PROJECTS_DIR = BASE_DIR / "workspace" / "projects"
INDEX_PATH = PROJECTS_DIR / "projects.json"
DEFAULT_ID = "default"
TYPES = {"month": "📅 月結 / 對數", "uat": "🧪 UAT", "audit": "🔎 審計", "other": "📁 其他"}
UAT_FIELDS = ("cases", "defects", "evidence", "map", "round")
RESERVED = {"con", "prn", "aux", "nul", *(f"com{i}" for i in range(1, 10)), *(f"lpt{i}" for i in range(1, 10))}


def _load() -> dict:
    data = read_json(INDEX_PATH, {})
    return {"items": data.get("items", []), "default": data.get("default", {})}


def load_error() -> str:
    """項目清單損壞嘅訊息；正常就係空白。"""
    try:
        _load()
    except JsonDataError as e:
        return str(e)
    return ""


def list_projects() -> list[dict]:
    """清單損壞時只剩「預設」；所有寫入都會用 _load 報錯，唔會覆寫個檔。"""
    data = {"items": [], "default": {}} if load_error() else _load()
    first = {"id": DEFAULT_ID, "name": "預設（共用資料夾）", "type": "other", "uat": data["default"].get("uat", {})}
    return [first, *data["items"]]


def get_project(pid: str):
    if pid != DEFAULT_ID:
        _load()  # 執行期間先損壞就要報錯，唔可以靜靜雞當項目唔存在
    return next((p for p in list_projects() if p["id"] == pid), None)


def folder_name(name: str) -> str:
    """項目名轉做 Windows 可以用嘅資料夾名。"""
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", re.sub(r"\.{2,}", ".", name)).strip(" .")[:60].strip(" .")
    if s.split(".")[0].strip().casefold() in RESERVED:
        s = f"_{s}"
    return s


def project_dirs(pid: str) -> tuple[Path, Path]:
    root = PROJECTS_DIR / pid
    return root / "data_in", root / "data_out"


def create_project(name: str, kind: str = "other") -> dict:
    name = re.sub(r"\s+", " ", name or "").strip()
    pid = folder_name(name)
    if not pid.strip("_"):
        raise ValueError("請輸入項目名稱")
    if pid.casefold() in {DEFAULT_ID, INDEX_PATH.name}:
        raise ValueError("呢個名稱係系統用，請改另一個")
    data = _load()
    if any(p["id"].casefold() == pid.casefold() for p in data["items"]):
        raise ValueError(f"已經有「{pid}」呢個項目")
    reused = (PROJECTS_DIR / pid).is_dir()  # 之前移除過但保留咗檔案
    for d in project_dirs(pid):
        d.mkdir(parents=True, exist_ok=True)
    item = {
        "id": pid,
        "name": name,
        "type": kind if kind in TYPES else "other",
        "created": datetime.now().strftime("%Y-%m-%d"),
        "uat": {},
    }
    data["items"].insert(0, item)
    write_json(INDEX_PATH, data)
    return {**item, "reused": reused}


def remove_project(pid: str) -> str:
    """只由清單移除；檔案原封不動，日後用同一個名就接返。"""
    data = _load()
    if not any(p["id"] == pid for p in data["items"]):
        raise ValueError("搵唔到呢個項目")
    data["items"] = [p for p in data["items"] if p["id"] != pid]
    write_json(INDEX_PATH, data)
    return (PROJECTS_DIR / pid).relative_to(BASE_DIR).as_posix()


def save_uat(pid: str, values: dict) -> dict:
    uat = {k: str(values.get(k) or "").strip() for k in UAT_FIELDS}
    data = _load()
    if pid == DEFAULT_ID:
        data["default"]["uat"] = uat
    else:
        item = next((p for p in data["items"] if p["id"] == pid), None)
        if not item:
            raise ValueError("搵唔到呢個項目")
        item["uat"] = uat
    write_json(INDEX_PATH, data)
    return uat
