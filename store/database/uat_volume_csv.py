#!/usr/bin/env python3
"""大量交易壓力測試檔產生器 (covers n300_py_023)

分批寫出十萬至一百萬列 CSV 而唔佔滿記憶體，附列數同金額控制總數。

Input :
    --rows       列數（預設 100000）
    --customers  客戶數目（預設 1000）
    --seed       隨機種子（預設 1）
Output:
    UAT_Volume.csv 同 UAT_Volume_control.json（列數、總額、SHA-256）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_volume_csv.py

Dependencies: 標準庫
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import random
import sys
import time
from pathlib import Path

def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def out_path(out, src, name):
    """輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。"""
    base = Path(src or ".")
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or (base if base.is_dir() else base.parent)) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    n, first = 2, p
    while p.exists():
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
        n += 1
    return p


def run(a):
    n, k, rnd = int(float(a.rows)), int(a.customers), random.Random(int(a.seed))
    if not 1 <= n <= 20_000_000:
        fail("--rows 要喺 1 至 20,000,000 之間")
    p, cents, h = out_path(a.out, ".", "UAT_Volume.csv"), 0, hashlib.sha256()
    d0, t0 = dt.date(2026, 1, 1), time.time()
    with open(p, "wb") as f:
        def put(text):
            b = text.encode("utf-8")
            f.write(b)
            h.update(b)
        put("\ufeffDocNo,Date,Customer,Currency,Amount,Description\r\n")
        for start in range(0, n, 10000):
            buf = []
            for i in range(start, min(start + 10000, n)):
                c = rnd.randrange(1, 10**7)
                cents += c
                buf.append(f"TESTVOL{i + 1:09d},{d0 + dt.timedelta(days=rnd.randrange(365))},TESTC{rnd.randrange(1, k + 1):06d},HKD,{c // 100}.{c % 100:02d},Volume test {i + 1}\r\n")
            put("".join(buf))
    ctl = {"file": p.name, "rows": n, "total": f"{cents // 100}.{cents % 100:02d}", "sha256": h.hexdigest()}
    q = p.with_name(p.stem + "_control.json")
    q.write_text(json.dumps(ctl, indent=2), encoding="utf-8")
    print(f"✅ {n:,} 列，總額 {cents / 100:,.2f}，{p.stat().st_size / 1e6:.1f} MB，用咗 {time.time() - t0:.1f} 秒 -> {p}\n控制總數 -> {q}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='大量交易壓力測試檔產生器')
    ap.add_argument("--rows", default='100000', help='列數')
    ap.add_argument("--customers", default='1000', help='客戶數目')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
