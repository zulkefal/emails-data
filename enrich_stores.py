#!/usr/bin/env python3
"""
Enrich Shopify stores with the signals that decide whether a lead is worth mailing.

CartRevive needs stores that take real DTC checkouts. A custom-printing or
wholesale shop that quotes by email has no abandoned-cart problem, so guessing
from the company name is not good enough — this probes each store instead.

Signals pulled per store:
  products      /products.json product count (Shopify's public endpoint)
  priced        how many of those products actually carry a price > 0
  currency      shop currency, when exposed
  b2b_flags     "wholesale only", "request a quote", "minimum order" copy
  marketing     Klaviyo / Omnisend / Privy / Mailchimp tags in the HTML
  verdict       DTC | B2B-ish | unclear

A DTC verdict means: priced products exist and no B2B gating copy dominates.
`marketing` matters for the pitch — a Klaviyo store already pays for email and
is a displacement target; a store with nothing is greenfield.

Usage:
    python3 enrich_stores.py shopify_stores.txt -o enriched.csv
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

B2B_PATTERNS = [
    r"wholesale\s+only", r"request\s+a?\s*quote", r"minimum\s+order",
    r"trade\s+account", r"bulk\s+order", r"get\s+a\s+quote",
    r"custom\s+quote", r"contact\s+us\s+for\s+pricing", r"MOQ\b",
    r"dealer\s+application", r"become\s+a\s+(?:retailer|dealer|stockist)",
]

MARKETING_TOOLS = {
    "Klaviyo": r"klaviyo",
    "Omnisend": r"omnisend",
    "Privy": r"privy\.com|privymktg",
    "Mailchimp": r"mailchimp|chimpstatic",
    "Attentive": r"attentive(?:mobile)?",
    "Postscript": r"postscript",
    "Recart": r"recart",
}

_lock = threading.Lock()


def log(m: str) -> None:
    with _lock:
        print(m, file=sys.stderr, flush=True)


def get(url: str, timeout: int):
    try:
        return requests.get(url, headers={"User-Agent": UA}, timeout=timeout, allow_redirects=True)
    except requests.RequestException:
        return None


def enrich(store: str, timeout: int) -> dict:
    row = {
        "store": store, "products": 0, "priced": 0, "min_price": "", "max_price": "",
        "currency": "", "b2b_flags": "", "marketing": "", "verdict": "unclear", "notes": "",
    }

    r = get(f"https://{store}/products.json?limit=250", timeout)
    if r is not None and r.status_code == 200:
        try:
            prods = json.loads(r.text).get("products", [])
            row["products"] = len(prods)
            prices = []
            for p in prods:
                for v in p.get("variants", []):
                    try:
                        val = float(v.get("price") or 0)
                    except (TypeError, ValueError):
                        continue
                    if val > 0:
                        prices.append(val)
            row["priced"] = len(prices)
            if prices:
                row["min_price"] = f"{min(prices):.2f}"
                row["max_price"] = f"{max(prices):.2f}"
        except (json.JSONDecodeError, ValueError, AttributeError):
            row["notes"] = "products.json unparseable"
    else:
        row["notes"] = "products.json blocked/absent"

    r = get(f"https://{store}/", timeout)
    if r is not None and r.status_code == 200 and r.text:
        body = r.text
        flags = [p for p in B2B_PATTERNS if re.search(p, body, re.I)]
        row["b2b_flags"] = ", ".join(
            re.sub(r"[\\\\?*+\[\]()|]|\\s\+|\\b", " ", f).strip() for f in flags
        )[:80]
        row["marketing"] = ", ".join(n for n, pat in MARKETING_TOOLS.items() if re.search(pat, body, re.I))
        m = re.search(r'Shopify\.currency\s*=\s*\{"active":"([A-Z]{3})"', body)
        if m:
            row["currency"] = m.group(1)

    # Verdict: real priced catalogue and not dominated by quote-gating copy.
    if row["priced"] >= 3 and len(row["b2b_flags"].split(",")) <= 2:
        row["verdict"] = "DTC"
    elif row["priced"] == 0 and row["products"] == 0:
        row["verdict"] = "B2B-ish" if row["b2b_flags"] else "unclear"
    elif row["b2b_flags"]:
        row["verdict"] = "B2B-ish"
    elif row["priced"] > 0:
        row["verdict"] = "DTC"
    return row


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="enriched.csv")
    ap.add_argument("--workers", type=int, default=5)
    ap.add_argument("--timeout", type=int, default=25)
    args = ap.parse_args()

    stores = []
    with open(args.input, encoding="utf-8") as fh:
        for ln in fh:
            s = ln.strip().lower()
            if s and not s.startswith("#") and s not in stores:
                stores.append(s)

    log(f"→ enriching {len(stores)} stores…\n")
    rows, done = [], 0
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(enrich, s, args.timeout): s for s in stores}
        for f in as_completed(futs):
            try:
                row = f.result()
            except Exception as e:
                row = {"store": futs[f], "products": 0, "priced": 0, "min_price": "", "max_price": "",
                       "currency": "", "b2b_flags": "", "marketing": "", "verdict": "error", "notes": str(e)}
            rows.append(row)
            done += 1
            log(
                f"  [{done}/{len(stores)}] {row['verdict']:<9} {row['store']:<30}"
                f"{row['products']:>4} prod  ${row['min_price'] or '-'}-{row['max_price'] or '-'}"
                f"  {row['marketing'] or '(no email tool)'}"
                + (f"  ⚠ {row['b2b_flags']}" if row["b2b_flags"] else "")
            )

    rows.sort(key=lambda r: (r["verdict"] != "DTC", r["store"]))
    fields = ["store", "verdict", "products", "priced", "min_price", "max_price",
              "currency", "marketing", "b2b_flags", "notes"]
    with open(args.output, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    log(f"\n  DTC: {sum(1 for r in rows if r['verdict']=='DTC')}/{len(rows)} → {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
