"""
檔案自動按月份 / 副檔名歸檔
預設為 dry 模式（只預覽唔實際搬檔），確認無誤再改用 move 模式複製歸檔到 data_out/archived。
依賴：標準庫
"""
import argparse
import os
import shutil
from datetime import datetime
from pathlib import Path

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--mode", default="dry", choices=["dry", "move"])
    args = parser.parse_args()

    files = [p for p in DATA_IN.iterdir() if p.is_file()]
    if not files:
        print("workspace/data_in/ 目前冇檔案需要歸檔。")
        return

    archive_root = DATA_OUT / "archived"
    print(f"歸檔模式：{'預覽 (dry-run)' if args.mode == 'dry' else '實際複製歸檔 (archived)'}")
    for p in sorted(files):
        ym = datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m")
        ext = p.suffix.lower().lstrip(".") or "other"
        dest_dir = archive_root / ym / ext
        dest = dest_dir / p.name
        print(f"  {p.name}  ->  archived/{ym}/{ext}/{p.name}")
        if args.mode == "move":
            dest_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(p, dest)

    if args.mode == "dry":
        print("\n提示：以上只係預覽，想實際輸出歸檔副本請將模式改為 move。")
    else:
        print(f"\n已完成複製歸檔，共整理 {len(files)} 個檔案到：{archive_root}")


if __name__ == "__main__":
    main()
