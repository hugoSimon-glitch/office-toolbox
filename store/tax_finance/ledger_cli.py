#!/usr/bin/env python3
"""Simple income / expense ledger in SQLite with CSV import / export (covers py_db_10).

For personal or small-company bookkeeping from the command line.
Commands
    add       --date 2026-12-05 --type expense --category Rent --amount 15000 --desc "Dec rent" [--account Bank]
    list      [--month 2026-12] [--category Rent]
    delete    --id 12                      (asks for confirmation; use --yes to skip)
    summary   [--month 2026-12 | --year 2026]   income / expense by category, net
    export    --month 2026-12 --out ledger_2026_12.csv   (UTF-8 BOM, opens in Excel)
    import    --csv bank_or_old_ledger.csv  (columns: date,type,category,amount,description[,account])
              duplicates (same date, type, category, amount, description) are skipped
Data is in ledger.db (or --db). Amounts are stored in cents (integers) so
totals never have floating-point rounding errors.

Examples
    python ledger_cli.py add --date 2026-12-01 --type income --category Fees --amount 38000 --desc "Client A"
    python ledger_cli.py summary --year 2026
    python ledger_cli.py export --month 2026-12 --out 2026_12.csv

Dependencies: sqlite3, csv (standard library)
"""
import argparse
import csv
import sqlite3
import sys
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

SCHEMA = """
CREATE TABLE IF NOT EXISTS entries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT NOT NULL,
    type TEXT NOT NULL CHECK (type IN ('income', 'expense')),
    category TEXT NOT NULL,
    amount_cents INTEGER NOT NULL CHECK (amount_cents >= 0),
    description TEXT DEFAULT '',
    account TEXT DEFAULT '',
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS ix_entries_date ON entries(date);
"""


def cents(x):
    return int((Decimal(str(x).replace(",", "")) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def money(c):
    return f"{c / 100:,.2f}"


def check_date(s):
    for f in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s.strip(), f).date().isoformat()
        except ValueError:
            pass
    raise SystemExit(f"Bad date: {s} (use yyyy-mm-dd)")


def period_filter(a):
    if getattr(a, "month", None):
        return "WHERE substr(date,1,7) = ?", [a.month]
    if getattr(a, "year", None):
        return "WHERE substr(date,1,4) = ?", [str(a.year)]
    return "", []


def main():
    ap = argparse.ArgumentParser(description="SQLite income / expense ledger")
    ap.add_argument("--db", default="ledger.db")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("add")
    p.add_argument("--date", default=date.today().isoformat())
    p.add_argument("--type", choices=["income", "expense"], required=True)
    p.add_argument("--category", required=True)
    p.add_argument("--amount", required=True)
    p.add_argument("--desc", default="")
    p.add_argument("--account", default="")
    p = sub.add_parser("list")
    p.add_argument("--month")
    p.add_argument("--category")
    p = sub.add_parser("delete")
    p.add_argument("--id", type=int, required=True)
    p.add_argument("--yes", action="store_true")
    p = sub.add_parser("summary")
    p.add_argument("--month")
    p.add_argument("--year", type=int)
    p = sub.add_parser("export")
    p.add_argument("--month")
    p.add_argument("--year", type=int)
    p.add_argument("--out", required=True)
    p = sub.add_parser("import")
    p.add_argument("--csv", required=True)
    a = ap.parse_args()

    con = sqlite3.connect(a.db)
    con.executescript(SCHEMA)
    now = datetime.now().isoformat(timespec="seconds")

    if a.cmd == "add":
        c = cents(a.amount)
        if c < 0:
            raise SystemExit("Amount must be positive; use --type to say income or expense.")
        cur = con.execute("INSERT INTO entries (date,type,category,amount_cents,description,account,created_at) VALUES (?,?,?,?,?,?,?)",
                          (check_date(a.date), a.type, a.category.strip(), c, a.desc, a.account, now))
        con.commit()
        print(f"Added #{cur.lastrowid}: {a.date} {a.type} {a.category} {money(c)}")

    elif a.cmd == "list":
        where, args = period_filter(a)
        if a.category:
            where += (" AND " if where else "WHERE ") + "category = ?"
            args.append(a.category)
        rows = con.execute(f"SELECT id,date,type,category,amount_cents,description FROM entries {where} ORDER BY date,id", args).fetchall()
        for r in rows:
            sign = "+" if r[2] == "income" else "-"
            print(f"#{r[0]:<5} {r[1]}  {r[2]:<7} {r[3]:<18} {sign}{money(r[4]):>14}  {r[5]}")
        print(f"{len(rows)} entr{'y' if len(rows) == 1 else 'ies'}")

    elif a.cmd == "delete":
        r = con.execute("SELECT id,date,type,category,amount_cents,description FROM entries WHERE id=?", (a.id,)).fetchone()
        if not r:
            raise SystemExit(f"No entry #{a.id}")
        print(f"#{r[0]} {r[1]} {r[2]} {r[3]} {money(r[4])} {r[5]}")
        if not a.yes and input("Delete this entry? (y/N) ").strip().lower() != "y":
            print("Cancelled.")
            return
        con.execute("DELETE FROM entries WHERE id=?", (a.id,))
        con.commit()
        print("Deleted.")

    elif a.cmd == "summary":
        where, args = period_filter(a)
        rows = con.execute(f"SELECT type, category, SUM(amount_cents) FROM entries {where} GROUP BY type, category ORDER BY type DESC, 3 DESC", args).fetchall()
        tot = {"income": 0, "expense": 0}
        for typ, cat, c in rows:
            tot[typ] += c
            print(f"{typ:<8} {cat:<20} {money(c):>15}")
        print("-" * 46)
        print(f"{'Income':<29} {money(tot['income']):>15}")
        print(f"{'Expense':<29} {money(tot['expense']):>15}")
        print(f"{'Net':<29} {money(tot['income'] - tot['expense']):>15}")

    elif a.cmd == "export":
        where, args = period_filter(a)
        rows = con.execute(f"SELECT id,date,type,category,amount_cents,description,account FROM entries {where} ORDER BY date,id", args).fetchall()
        with open(a.out, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["id", "date", "type", "category", "amount", "signed_amount", "description", "account"])
            for r in rows:
                amt = r[4] / 100
                w.writerow([r[0], r[1], r[2], r[3], f"{amt:.2f}", f"{amt if r[2] == 'income' else -amt:.2f}", r[5], r[6]])
        print(f"{len(rows)} entr{'y' if len(rows) == 1 else 'ies'} -> {a.out}")

    elif a.cmd == "import":
        added = skipped = 0
        with open(a.csv, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                row = {k.strip().lower(): (v or "").strip() for k, v in row.items() if k}
                typ = row.get("type", "").lower()
                if typ not in ("income", "expense"):
                    print("Skipped (type must be income/expense):", row, file=sys.stderr)
                    skipped += 1
                    continue
                vals = (check_date(row["date"]), typ, row.get("category", "Uncategorised"), cents(row["amount"]), row.get("description", ""))
                if con.execute("SELECT 1 FROM entries WHERE date=? AND type=? AND category=? AND amount_cents=? AND description=?", vals).fetchone():
                    skipped += 1
                    continue
                con.execute("INSERT INTO entries (date,type,category,amount_cents,description,account,created_at) VALUES (?,?,?,?,?,?,?)",
                            vals + (row.get("account", ""), now))
                added += 1
        con.commit()
        print(f"Imported {added}, skipped {skipped} (duplicates / bad rows).")
    con.close()


if __name__ == "__main__":
    main()
