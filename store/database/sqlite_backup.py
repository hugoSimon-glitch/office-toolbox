#!/usr/bin/env python3
"""Safe, dated SQLite backups that keep the last N copies (covers py_db_03).

Uses SQLite's own online backup API (sqlite3.Connection.backup), so the copy
is consistent even if another program is writing to the database at the
time - unlike a plain file copy. After the copy, PRAGMA integrity_check is
run on the backup; a bad copy is deleted and the script exits with an error.

Backup name: <backup-dir>/<db name>_YYYYMMDD_HHMMSS.db
--keep N    keeps the newest N backups of this database (default 14)
--zip       also stores the backup zipped (shutil.make_archive) to save space

Example
    python sqlite_backup.py --db finance.db
    python sqlite_backup.py --db D:\\data\\ledger.db --backup-dir E:\\backup --keep 30 --zip

Schedule it with Windows Task Scheduler (daily) for automatic backups.

Dependencies: sqlite3, shutil (standard library)
"""
import argparse
import re
import shutil
import sqlite3
import sys
from datetime import datetime
from pathlib import Path


def main():
    ap = argparse.ArgumentParser(description="SQLite backup with rotation")
    ap.add_argument("--db", required=True)
    ap.add_argument("--backup-dir", default="backup")
    ap.add_argument("--keep", type=int, default=14)
    ap.add_argument("--zip", action="store_true")
    a = ap.parse_args()

    src_path = Path(a.db)
    if not src_path.exists():
        raise SystemExit(f"Database not found: {src_path}")
    bdir = Path(a.backup_dir)
    bdir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst_path = bdir / f"{src_path.stem}_{stamp}.db"

    src = sqlite3.connect(f"file:{src_path.resolve()}?mode=ro", uri=True)
    dst = sqlite3.connect(dst_path)
    with dst:
        src.backup(dst, pages=1024)
    src.close()
    ok = dst.execute("PRAGMA integrity_check").fetchone()[0]
    tables = dst.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table'").fetchone()[0]
    dst.close()
    if ok != "ok":
        dst_path.unlink(missing_ok=True)
        sys.exit(f"Backup failed integrity check ({ok}) - removed.")

    size = dst_path.stat().st_size
    print(f"Backup OK: {dst_path}  ({size / 1e6:.2f} MB, {tables} tables)")
    if a.zip:
        z = shutil.make_archive(str(dst_path.with_suffix("")), "zip", root_dir=bdir, base_dir=dst_path.name)
        dst_path.unlink()
        print(f"Zipped: {z}")

    pat = re.compile(rf"^{re.escape(src_path.stem)}_\d{{8}}_\d{{6}}\.(db|zip)$")
    backups = sorted((p for p in bdir.iterdir() if pat.match(p.name)), key=lambda p: p.name, reverse=True)
    for old in backups[a.keep:]:
        old.unlink()
        print(f"Removed old backup: {old.name}")
    print(f"Backups kept: {min(len(backups), a.keep)}")


if __name__ == "__main__":
    main()
