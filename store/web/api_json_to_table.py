#!/usr/bin/env python3
"""Call a public JSON API, flatten the records and save as CSV / Excel (covers py_scr_10).

    python api_json_to_table.py --url "https://<api>/v1/rates" --records "result.records" --out rates.xlsx
    python api_json_to_table.py --url "https://<api>/items" --param "limit=100" --page-param page --max-pages 20
    python api_json_to_table.py --url "https://<api>/items" --param "pagesize=100" --offset-param offset --page-size 100

* --records: dotted path to the list of records inside the JSON
  (e.g. "data", "result.records"); omitted -> the first list found
* nested fields are flattened: {"a": {"b": 1}} -> column "a.b";
  lists of values are joined with "; "
* paging: --page-param (1, 2, 3 ...) or --offset-param (0, size, 2*size ...);
  stops when a page returns no records or --max-pages is reached
* --header "X-Api-Key: ..." for APIs that need a free key you were given
  (keep keys out of shared scripts - pass them on the command line or set
  the API_KEY environment variable and use --header-env)
* --append adds the rows to an existing CSV with a "_fetched_at" column, so
  a scheduled run builds up a history
Use only APIs whose terms allow this; respect their rate limits (--pause).

Dependencies: requests, pandas
"""
import argparse
import os
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"


def dig(obj, path):
    if path:
        for part in path.split("."):
            obj = obj[int(part)] if isinstance(obj, list) else obj[part]
        return obj
    if isinstance(obj, list):
        return obj
    if isinstance(obj, dict):
        for v in obj.values():
            if isinstance(v, list):
                return v
            if isinstance(v, dict):
                found = dig(v, "")
                if found:
                    return found
    return []


def flatten(records):
    df = pd.json_normalize(records, sep=".")
    for c in df.columns:
        if df[c].map(lambda v: isinstance(v, list)).any():
            df[c] = df[c].map(lambda v: "; ".join(map(str, v)) if isinstance(v, list) else v)
    return df


def main():
    ap = argparse.ArgumentParser(description="JSON API -> CSV / Excel")
    ap.add_argument("--url", required=True)
    ap.add_argument("--param", action="append", default=[], help="name=value query parameter")
    ap.add_argument("--header", action="append", default=[], help='"Name: value"')
    ap.add_argument("--header-env", help='"Name:ENV_VAR" - header value read from an environment variable')
    ap.add_argument("--records", default="", help="dotted path to the record list")
    ap.add_argument("--page-param")
    ap.add_argument("--offset-param")
    ap.add_argument("--page-size", type=int, default=100)
    ap.add_argument("--max-pages", type=int, default=1)
    ap.add_argument("--pause", type=float, default=1.0)
    ap.add_argument("--append", action="store_true")
    ap.add_argument("--out", default="api_data.csv")
    a = ap.parse_args()

    params = dict(p.split("=", 1) for p in a.param)
    headers = {"User-Agent": UA, "Accept": "application/json"}
    for h in a.header:
        k, v = h.split(":", 1)
        headers[k.strip()] = v.strip()
    if a.header_env:
        k, env = a.header_env.split(":", 1)
        if env.strip() not in os.environ:
            sys.exit(f"Environment variable {env.strip()} is not set.")
        headers[k.strip()] = os.environ[env.strip()]

    all_rec = []
    for page in range(a.max_pages):
        p = dict(params)
        if a.page_param:
            p[a.page_param] = page + 1
        if a.offset_param:
            p[a.offset_param] = page * a.page_size
        r = requests.get(a.url, params=p, headers=headers, timeout=60)
        if r.status_code == 429:
            print("Rate limited (429) - stopping. Try a larger --pause.")
            break
        r.raise_for_status()
        recs = dig(r.json(), a.records)
        if isinstance(recs, dict):
            recs = [recs]
        print(f"page {page + 1}: {len(recs)} record(s)")
        if not recs:
            break
        all_rec += recs
        if not (a.page_param or a.offset_param):
            break
        time.sleep(a.pause)

    if not all_rec:
        sys.exit("No records returned.")
    df = flatten(all_rec)
    df["_fetched_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    out = Path(a.out)
    if out.suffix.lower() == ".xlsx":
        if a.append and out.exists():
            df = pd.concat([pd.read_excel(out), df], ignore_index=True)
        df.to_excel(out, index=False)
    else:
        if a.append and out.exists():
            df = pd.concat([pd.read_csv(out), df], ignore_index=True)
        df.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"{len(all_rec)} record(s), {df.shape[1]} column(s) -> {out}")


if __name__ == "__main__":
    main()
