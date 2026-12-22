#!/usr/bin/env python3
"""自動產生假測試數據填入 SQLite (covers py2_db_03)

Makes a database of made-up customers, suppliers, invoices, invoice lines and
payments, so you can test scripts or show a database to an AI tool without real
client data. Every name, phone, address and number is invented; nothing is
taken from real records. The same --seed always gives the same data.

Input : options only
          --db        output file (default fake_accounts.db; must not exist
                      unless you add --overwrite)
          --customers --suppliers --invoices  how many of each
          --start / --end  invoice date range
          --seed      random seed (default 42)
Output: SQLite file with tables customers, suppliers, invoices, invoice_lines,
        payments (with foreign keys), and a view v_ar_open (unpaid balance per
        invoice). Some invoices are part-paid or unpaid on purpose, a few
        payments are late, and about 1% of invoices are exact duplicates, so
        checks like aging and duplicate detection have something to find.

Example
    python fake_test_data.py
    python fake_test_data.py --db demo.db --customers 200 --invoices 5000 --seed 7 --overwrite

Dependencies: none (sqlite3, random are in the standard library)
"""
import argparse
import random
import sqlite3
from datetime import date, timedelta
from pathlib import Path

SURNAMES = ["Chan", "Wong", "Lee", "Cheung", "Lau", "Ng", "Ho", "Leung", "Lam", "Tsang", "Chow", "Yeung", "Fung", "Tam", "Kwok"]
WORDS = ["Harbour", "Peak", "Lotus", "Jade", "Pearl", "Dragon", "Golden", "Victoria", "Kowloon", "Orchid", "Summit", "Bamboo",
         "Silver", "Crystal", "Phoenix", "Maple", "Ocean", "Sunrise"]
TRADES = ["Trading", "Engineering", "Logistics", "Catering", "Design", "Consulting", "Printing", "Electronics", "Garments", "Interiors"]
SUFFIX = ["Limited", "Co. Ltd", "Company Limited", "(HK) Limited", "Holdings Limited"]
DISTRICTS = ["Kwun Tong", "Tsuen Wan", "Sha Tin", "Mong Kok", "Wan Chai", "Central", "Kwai Chung", "Tuen Mun", "Yuen Long", "Sai Kung"]
ITEMS = [("Consulting hours", 800, 1500), ("Printing job", 500, 8000), ("Spare parts", 50, 900), ("Installation", 1500, 12000),
         ("Monthly service fee", 2000, 20000), ("Design fee", 3000, 30000), ("Delivery charge", 80, 600)]


def company(rng):
    return f"{rng.choice(WORDS)} {rng.choice(TRADES)} {rng.choice(SUFFIX)}"


def phone(rng):
    return f"{rng.choice('235679')}{rng.randint(0, 9999999):07d}"


def main():
    ap = argparse.ArgumentParser(description="Create fake accounting test data in SQLite")
    ap.add_argument("--db", default="fake_accounts.db")
    ap.add_argument("--customers", type=int, default=50)
    ap.add_argument("--suppliers", type=int, default=20)
    ap.add_argument("--invoices", type=int, default=500)
    ap.add_argument("--start", default="2026-01-01")
    ap.add_argument("--end", default="2026-12-31")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--overwrite", action="store_true")
    a = ap.parse_args()
    p = Path(a.db)
    if p.exists():
        if not a.overwrite:
            raise SystemExit(f"{p} exists; add --overwrite to replace it")
        p.unlink()
    rng = random.Random(a.seed)
    con = sqlite3.connect(p)
    con.executescript("""
    PRAGMA foreign_keys = ON;
    CREATE TABLE customers (customer_id TEXT PRIMARY KEY, name TEXT, contact TEXT, phone TEXT, district TEXT, credit_days INTEGER);
    CREATE TABLE suppliers (supplier_id TEXT PRIMARY KEY, name TEXT, phone TEXT, bank_account TEXT);
    CREATE TABLE invoices (invoice_no TEXT PRIMARY KEY, customer_id TEXT REFERENCES customers, invoice_date TEXT, due_date TEXT, total REAL);
    CREATE TABLE invoice_lines (invoice_no TEXT REFERENCES invoices, line_no INTEGER, description TEXT, qty REAL, unit_price REAL, amount REAL,
                                PRIMARY KEY (invoice_no, line_no));
    CREATE TABLE payments (payment_id INTEGER PRIMARY KEY, invoice_no TEXT REFERENCES invoices, pay_date TEXT, amount REAL, method TEXT);
    """)
    custs = []
    for i in range(1, a.customers + 1):
        cid = f"C{i:04d}"
        custs.append((cid, rng.choice([30, 30, 60, 90])))
        con.execute("INSERT INTO customers VALUES (?,?,?,?,?,?)",
                    (cid, company(rng), f"{rng.choice(['Mr', 'Ms'])} {rng.choice(SURNAMES)}", phone(rng), rng.choice(DISTRICTS), custs[-1][1]))
    for i in range(1, a.suppliers + 1):
        con.execute("INSERT INTO suppliers VALUES (?,?,?,?)",
                    (f"S{i:04d}", company(rng), phone(rng), f"999-{rng.randint(100000, 999999)}-{rng.randint(100, 999)}"))
    d0, d1 = date.fromisoformat(a.start), date.fromisoformat(a.end)
    span = (d1 - d0).days
    inv_rows = []
    for i in range(1, a.invoices + 1):
        cid, days = rng.choice(custs)
        d = d0 + timedelta(days=rng.randint(0, span))
        no = f"INV{d.year}-{i:05d}"
        lines, total = [], 0.0
        for ln in range(1, rng.randint(1, 4) + 1):
            desc, lo, hi = rng.choice(ITEMS)
            qty = rng.randint(1, 10)
            price = round(rng.uniform(lo, hi), 2)
            amt = round(qty * price, 2)
            total = round(total + amt, 2)
            lines.append((no, ln, desc, qty, price, amt))
        con.execute("INSERT INTO invoices VALUES (?,?,?,?,?)", (no, cid, d.isoformat(), (d + timedelta(days=days)).isoformat(), total))
        con.executemany("INSERT INTO invoice_lines VALUES (?,?,?,?,?,?)", lines)
        inv_rows.append((no, cid, d, days, total, lines))
        r = rng.random()
        if r < 0.7:
            pay = d + timedelta(days=rng.randint(5, days + (40 if rng.random() < 0.15 else 0)))
            if pay <= d1:
                con.execute("INSERT INTO payments (invoice_no, pay_date, amount, method) VALUES (?,?,?,?)",
                            (no, pay.isoformat(), total, rng.choice(["FPS", "Cheque", "Bank transfer"])))
        elif r < 0.85:
            con.execute("INSERT INTO payments (invoice_no, pay_date, amount, method) VALUES (?,?,?,?)",
                        (no, (d + timedelta(days=rng.randint(5, 30))).isoformat(), round(total * rng.choice([0.3, 0.5]), 2), "FPS"))
    dups = max(1, a.invoices // 100)
    for j, (no, cid, d, days, total, lines) in enumerate(rng.sample(inv_rows, min(dups, len(inv_rows))), 1):
        dno = f"{no}-D{j}"
        con.execute("INSERT INTO invoices VALUES (?,?,?,?,?)", (dno, cid, d.isoformat(), (d + timedelta(days=days)).isoformat(), total))
        con.executemany("INSERT INTO invoice_lines VALUES (?,?,?,?,?,?)", [(dno,) + l[1:] for l in lines])
    con.executescript("""
    CREATE VIEW v_ar_open AS
    SELECT i.invoice_no, i.customer_id, i.invoice_date, i.due_date, i.total,
           IFNULL(SUM(p.amount), 0) AS paid, ROUND(i.total - IFNULL(SUM(p.amount), 0), 2) AS open_balance
    FROM invoices i LEFT JOIN payments p ON p.invoice_no = i.invoice_no
    GROUP BY i.invoice_no HAVING open_balance > 0.005;
    """)
    con.commit()
    counts = {t: con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0] for t in ["customers", "suppliers", "invoices", "invoice_lines", "payments", "v_ar_open"]}
    con.close()
    print(", ".join(f"{k} {v}" for k, v in counts.items()), f"-> {p}")


if __name__ == "__main__":
    main()
