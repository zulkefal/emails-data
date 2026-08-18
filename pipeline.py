#!/usr/bin/env python3
"""
One-command pipeline over every Apollo export in data/.

Drop a new Details_*.xlsx in and run this. It discovers all exports, works out
which store domains it has never seen, probes only those, appends them to the
caches, DNS-verifies the addresses, and rebuilds leads/Ecommerce_Leads.xlsx —
the single list. Re-running after adding one file costs
one file's worth of requests, not the whole history's.

    python pipeline.py              # incremental
    python pipeline.py --seed       # import pre-cache CSVs first
    python pipeline.py --refresh    # re-probe everything

Stages, each cached in its own CSV:
    cache_platforms.csv   Shopify / Woo / Wix / dead        (detect_shopify)
    cache_support.csv     HOT / WARM / COLD support stack   (detect_support_stack)
    cache_emails.csv      public contact address            (extract_emails)
    cache_enriched.csv    DTC verdict, Shopify stores only  (enrich_stores)
"""

from __future__ import annotations

import argparse
import csv
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlparse

import openpyxl

import detect_shopify
import detect_support_stack
import enrich_stores
import extract_emails

HERE = Path(__file__).parent
DATA_DIR = Path(os.environ.get("DATA_DIR") or (HERE / "data"))
USED_DIR = Path(os.environ.get("USED_DIR") or (HERE / "usedData"))
LEADS_DIR = Path(os.environ.get("LEADS_DIR") or (HERE / "leads"))
for _d in (DATA_DIR, USED_DIR, LEADS_DIR):
    _d.mkdir(exist_ok=True)


def apollo_files():
    """Every Apollo export, from BOTH the inbox and the archive.

    usedData/ is still read, never just stored. The build scripts pull contact
    name, job title, employee count, country and LinkedIn URL straight out of
    the exports at build time — not only while probing — so deleting a processed
    file would silently blank those columns on the next rebuild.

    Any .xlsx works; the filename does not matter. Excel lock files are skipped.
    """
    seen, out = set(), []
    for d in (DATA_DIR, USED_DIR):
        for p in sorted(d.glob("*.xlsx")):
            if p.name.startswith("~$") or p.name in seen:
                continue
            seen.add(p.name)
            out.append(p)
    return out

CACHES = {
    "platforms": HERE / "cache_platforms.csv",
    "support": HERE / "cache_support.csv",
    "emails": HERE / "cache_emails.csv",
    "enriched": HERE / "cache_enriched.csv",
}

# Pre-cache runs, folded in by --seed so their requests are not repeated.
SEEDS = {
    "platforms": [HERE / "platforms.csv", HERE / "platforms2.csv"],
    "support": [HERE / "support_stack.csv"],
    "emails": [HERE / "cartrevive_leads.csv", HERE / "leads2.csv",
               HERE / "leads_nonshopify.csv", HERE / "leads_fix.csv"],
    "enriched": [HERE / "enriched.csv"],
}


def host(u: str) -> str:
    u = (u or "").strip()
    if not u:
        return ""
    if "://" not in u:
        u = "https://" + u
    h = (urlparse(u).hostname or "").lower()
    return h[4:] if h.startswith("www.") else h


def read_cache(path: Path, key: str = "store") -> dict[str, dict]:
    if not path.exists():
        return {}
    out = {}
    for r in csv.DictReader(path.open()):
        k = r.get(key) or r.get("site")
        if k:
            out[k] = r
    return out


def write_cache(path: Path, rows: dict[str, dict], fields: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        for k in sorted(rows):
            w.writerow(rows[k])


def discover_sites() -> tuple[list[str], list[Path]]:
    files = apollo_files()
    sites, seen = [], set()
    for p in files:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = ws.iter_rows(values_only=True)
        hdr = [str(h).strip() if h else "" for h in next(rows)]
        try:
            idx = hdr.index("Company Website")
        except ValueError:
            continue
        for r in rows:
            if r and len(r) > idx:
                h = host(str(r[idx] or ""))
                if h and h not in seen:
                    seen.add(h)
                    sites.append(h)
    return sites, files


def run_stage(name: str, sites: list[str], fn, fields: list[str], workers: int, refresh: bool):
    cache = {} if refresh else read_cache(CACHES[name])
    todo = [s for s in sites if s not in cache]
    if not todo:
        print(f"  {name:<10} cached ({len(cache)}), 0 new")
        return cache
    print(f"  {name:<10} cached ({len(cache)}), probing {len(todo)} new…")
    done = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futs = {pool.submit(fn, s): s for s in todo}
        for f in as_completed(futs):
            s = futs[f]
            try:
                cache[s] = f.result()
            except Exception as exc:
                cache[s] = {"store": s, "site": s, "notes": f"error: {exc}"}
            done += 1
            if done % 10 == 0 or done == len(todo):
                print(f"    {done}/{len(todo)}", flush=True)
    write_cache(CACHES[name], cache, fields)
    return cache



def archive_exports(files):
    """Move processed exports from data/ to usedData/ after a successful run.

    Moved, never deleted — the build scripts read the exports again to fill in
    contact names, titles and countries, so a deleted file silently blanks those
    columns on the next rebuild. A name collision keeps both copies.
    """
    moved = []
    for f in files:
        if f.parent != DATA_DIR:
            continue                      # already archived
        dest = USED_DIR / f.name
        if dest.exists():
            dest = USED_DIR / f"{f.stem}__{f.stat().st_mtime_ns}{f.suffix}"
        f.rename(dest)
        moved.append(dest.name)
    return moved


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--seed", action="store_true", help="fold pre-cache CSVs into the caches first")
    ap.add_argument("--refresh", action="store_true", help="ignore caches and re-probe everything")
    ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--timeout", type=int, default=25)
    args = ap.parse_args()

    if args.seed:
        print("Seeding caches from earlier runs…")
        for name, paths in SEEDS.items():
            merged = read_cache(CACHES[name])
            for p in paths:
                for k, r in read_cache(p).items():
                    r.setdefault("store", k)
                    # A later seed only wins if it actually carries an address.
                    if k not in merged or (r.get("email") and not merged[k].get("email")):
                        merged[k] = r
                    elif r.get("email") and merged[k].get("email") and p == paths[-1]:
                        merged[k] = r
            if merged:
                fields = list({f for r in merged.values() for f in r})
                order = ["store", "site"] + [f for f in fields if f not in ("store", "site")]
                write_cache(CACHES[name], merged, order)
                print(f"  {name:<10} seeded {len(merged)}")

    sites, files = discover_sites()
    print(f"\n{len(files)} export(s) → {len(sites)} unique store domains")
    for p in files:
        print(f"  · {p.name}")
    print()

    plat = run_stage(
        "platforms", sites,
        lambda s: {**detect_shopify.probe(s, args.timeout), "store": s},
        ["store", "site", "platform", "is_shopify", "signal", "final_url", "http_status", "notes"],
        args.workers, args.refresh,
    )
    run_stage(
        "support", sites,
        lambda s: detect_support_stack.probe(s, args.timeout),
        ["store", "verdict", "helpdesk", "livechat", "self_serve", "phone", "whatsapp",
         "contact_form", "hours_promised", "products", "notes"],
        args.workers, args.refresh,
    )
    run_stage(
        "emails", sites,
        lambda s: extract_emails.harvest(s, args.timeout, 0.4),
        ["store", "email", "email_type", "source_url", "all_emails", "status"],
        args.workers, args.refresh,
    )
    # DTC enrichment only matters where CartRevive could actually install.
    shopify = [s for s in sites if plat.get(s, {}).get("is_shopify") == "yes"]
    print(f"  (enriching {len(shopify)} Shopify stores for DTC verdict)")
    run_stage(
        "enriched", shopify,
        lambda s: enrich_stores.enrich(s, args.timeout),
        ["store", "verdict", "products", "priced", "min_price", "max_price",
         "currency", "marketing", "b2b_flags", "notes"],
        args.workers, args.refresh,
    )

    # DNS deliverability, then the one list. Order matters: the builder reads
    # verified_emails.csv, so verifying after the build would leave every
    # freshly-probed address reading UNCHECKED until the next run.
    print("\nVerifying deliverability (DNS)…")
    mx_out = HERE / "verified_emails.csv"
    rc = subprocess.call([sys.executable, str(HERE / "verify_mx.py"),
                          str(CACHES["emails"]), "-o", str(mx_out),
                          "--workers", str(min(args.workers, 4))])
    if rc != 0:
        print("! verify_mx failed — MX columns will read UNCHECKED", file=sys.stderr)

    print("\nBuilding the ecommerce lead list…")
    rc = subprocess.call([sys.executable, str(HERE / "build_ecommerce_list.py")])

    if rc == 0:
        moved = archive_exports(files)
        if moved:
            print(f"\nArchived {len(moved)} export(s) to {USED_DIR.name}/:")
            for m in moved:
                print(f"  · {m}")
            print("  (still read on every rebuild — do not delete them)")
    return rc


if __name__ == "__main__":
    sys.exit(main())
