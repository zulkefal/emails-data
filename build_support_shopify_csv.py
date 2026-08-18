#!/usr/bin/env python3
"""
Shopify-only slice of the support campaign, in the requested outreach format.

Columns, in the order asked for:
    Email, Store Name, Store URL, Sub-niche, Pain Signal, Country,
    Owner First Name, Size Proxy, Notes/Flags   (+ supporting evidence columns)

Sub-niche comes from the store's own /products.json, not from Apollo. Apollo's
Industry field says "apparel & fashion" for 172 of 212 stores, which is useless
for segmenting copy; `product_type` and `tags` are set by the merchant and
describe what they actually sell. Apollo Keywords is the fallback when a store
blocks the endpoint.

Size Proxy is NOT revenue. Apollo's exports carry no revenue field and a catalogue
count cannot be converted into one honestly — a 250-SKU store might do $2k or
$200k a month. What is here is the evidence (catalogue size, price range) plus a
qualitative band. For real revenue bands, StoreLeads sells them per store.

Usage:
    python3 build_support_shopify_csv.py
    python3 build_support_shopify_csv.py --xlsx     # also write .xlsx
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import threading
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlparse

import openpyxl
import requests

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
SRC = LEADS_DIR / "Support_Leads.xlsx"
CACHE_NICHE = HERE / "cache_niche.csv"
OUT_CSV = LEADS_DIR / "Support_Leads_Shopify.csv"
OUT_XLSX = LEADS_DIR / "Support_Leads_Shopify.xlsx"

# An honest client string, deliberately NOT a spoofed browser one. Shopify's bot
# protection answers /products.json with 403 when a Chrome User-Agent makes a raw
# API call — browser UA plus no browser fingerprint reads as evasion. A plain
# tool identifier gets 200. Verified per-store: chrome-UA=403, tool-UA=200.
UA = "LeadResearch/1.0 (Shopify public product feed reader)"

FREE_MAIL = {"gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com",
             "icloud.com", "me.com", "live.com", "msn.com"}

# Ordered most-specific first: the first match wins, so "swimwear" must be tested
# before the generic "women's" bucket.
NICHE_RULES = [
    ("Swimwear", r"swim|bikini|board ?short|rash ?guard|beachwear"),
    ("Lingerie & intimates", r"lingerie|intimate|bralette|underwear|panties|shapewear"),
    ("Western & country", r"western|cowgirl|cowboy|rodeo|turquoise|boho ?west"),
    ("Denim", r"\bdenim\b|\bjeans\b"),
    ("Activewear & athleisure", r"activewear|athleisure|athletic|legging|workout|gym|performance ?wear|yoga"),
    ("Streetwear", r"streetwear|street ?style|hoodie|skate|graphic ?tee|snapback|urban"),
    ("Headwear & hats", r"\bhats?\b|headwear|\bcaps?\b|beanie|trucker"),
    ("Footwear", r"footwear|\bshoes?\b|\bboots?\b|sneaker|sandal|heels"),
    ("Jewelry & accessories", r"jewel|necklace|earring|bracelet|\bring\b|pendant|charm"),
    ("Bags & leather goods", r"\bbags?\b|handbag|purse|tote|backpack|leather ?goods|wallet"),
    ("Kids & baby", r"\bkids?\b|children|toddler|baby|infant|tween|youth|onesie"),
    ("Pet products", r"\bpet\b|\bdog\b|\bcat\b|collar|leash|pet ?supply"),
    ("Bridal & occasion", r"bridal|\bwedding\b|bridesmaid|prom|formal ?wear|gown"),
    ("Plus size", r"plus ?size|curve|extended ?size"),
    ("Socks & hosiery", r"\bsocks?\b|hosiery|tights|stockings"),
    ("Golf", r"\bgolf\b"),
    ("Military & first responder", r"military|veteran|firefighter|firehouse|\bpolice\b|law ?enforcement|tactical|first ?responder|thin ?blue ?line"),
    ("Medical & scrubs", r"\bscrubs?\b|\bmedical\b|\bnurse|\bdental\b|clinic"),
    ("Dancewear", r"dancewear|\bdance\b|ballet|leotard|\bcheer\b"),
    ("Maternity & nursing", r"maternity|nursing ?(bra|wear|top)|postpartum|pregnan"),
    ("Moto & powersports", r"\bmoto\b|motorcycle|powersport|dirt ?bike|\bhelmets?\b"),
    ("Custom print & embroidery", r"screen ?print|embroid|sublimat|custom ?print|dtg|heat ?transfer|monogram"),
    ("Team & school apparel", r"team ?(sports|wear|apparel)|collegiate|school ?spirit|varsity|mascot|uniform|jersey"),
    ("Workwear & safety", r"workwear|hi.?vis|safety|flame ?resistant|\bppe\b|industrial"),
    ("Outdoor & adventure", r"outdoor|hiking|camping|fishing|hunting|surf|snowboard|adventure"),
    ("Band & music merch", r"band ?merch|\bvinyl\b|\balbum\b|concert|music"),
    ("Beauty & skincare", r"skincare|\bbeauty\b|cosmetic|makeup|serum|lotion|fragrance|candle"),
    ("Home & gift", r"home ?decor|\bgift\b|mug|tumbler|blanket|kitchen|wall ?art|stationery"),
    ("Vintage & thrift", r"vintage|thrift|pre.?loved|second ?hand|retro"),
    ("Men's apparel", r"\bmen'?s?\b|menswear|\bhim\b"),
    ("Women's boutique", r"\bwomen'?s?\b|womenswear|boutique|\bdress(es)?\b|\bblouse|\bskirt|\btops?\b"),
    ("Apparel — general", r"apparel|clothing|\bt.?shirts?\b|\btees?\b|sweatshirt|garment"),
]

_lock = threading.Lock()


def log(m: str) -> None:
    with _lock:
        print(m, file=sys.stderr, flush=True)


GENERIC = "Apparel — general"


def classify(text: str) -> str:
    t = (text or "").lower()
    hits = [name for name, pat in NICHE_RULES if re.search(pat, t)]
    return ", ".join(hits[:2]) if hits else ""


def is_specific(niche: str) -> bool:
    """True when the classification says something more than 'sells clothes'."""
    return bool(niche) and any(p.strip() != GENERIC for p in niche.split(","))


def name_signal(store_name: str, domain: str) -> str:
    """Store names carry real category signal — 'Calily Bridal', 'kopasocks.com'.

    Shopify rate-limits /products.json per IP at this volume, so for most stores
    the name and the Apollo keywords are the only signals available. Splitting the
    domain on non-letters lets a run-together name still match.
    """
    stem = re.sub(r"\.(com|net|org|co|shop|store|us|la|io|clothing)$", "", domain or "")
    return f"{store_name} {re.sub(r'[^a-z]+', ' ', stem.lower())}"


def fetch_niche(store: str, timeout: int = 25) -> dict:
    """Read the merchant's own product taxonomy off /products.json.

    Retries matter here: probing 200 stores back to back draws 429s and connection
    resets, and a single-attempt failure is indistinguishable from a store that
    genuinely has no catalogue. Without retries this silently reported 158 of 212
    stores as empty when 150 of them had full catalogues.
    """
    row = {"store": store, "product_types": "", "tags": "", "titles": "",
           "products": "", "min_price": "", "max_price": "", "probe": "failed"}
    prods = None
    for attempt in range(3):
        try:
            r = requests.get(f"https://{store}/products.json?limit=250",
                             headers={"User-Agent": UA}, timeout=timeout)
            if r.status_code == 200:
                prods = json.loads(r.text).get("products", [])
                break
            if r.status_code in (429, 430, 500, 502, 503, 520, 522):
                time.sleep(2.5 * (attempt + 1))
                continue
            row["probe"] = f"http {r.status_code}"   # 401/404 — endpoint disabled
            return row
        except (requests.RequestException, json.JSONDecodeError, ValueError, AttributeError):
            time.sleep(2.0 * (attempt + 1))
    if prods is None:
        return row
    row["probe"] = "ok"

    types, tags, titles, prices = Counter(), Counter(), [], []
    for p in prods:
        if p.get("product_type"):
            types[str(p["product_type"]).strip().lower()] += 1
        for t in (p.get("tags") or []):
            tags[str(t).strip().lower()] += 1
        if p.get("title"):
            titles.append(str(p["title"]))
        for v in p.get("variants", []):
            try:
                val = float(v.get("price") or 0)
            except (TypeError, ValueError):
                continue
            if val > 0:
                prices.append(val)

    row["products"] = len(prods)
    row["product_types"] = "; ".join(t for t, _ in types.most_common(8))
    row["tags"] = "; ".join(t for t, _ in tags.most_common(20))
    row["titles"] = " | ".join(titles[:40])
    if prices:
        row["min_price"] = f"{min(prices):.0f}"
        row["max_price"] = f"{max(prices):.0f}"
    return row


def apollo_keywords() -> dict[str, str]:
    out = {}
    for p in apollo_files():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = ws.iter_rows(values_only=True)
        hdr = [str(h).strip() if h else "" for h in next(rows)]
        try:
            wi, ki = hdr.index("Company Website"), hdr.index("Keywords")
        except ValueError:
            continue
        for r in rows:
            if not r or len(r) <= max(wi, ki):
                continue
            u = str(r[wi] or "").strip()
            if not u:
                continue
            if "://" not in u:
                u = "https://" + u
            h = (urlparse(u).hostname or "").lower()
            h = h[4:] if h.startswith("www.") else h
            kw = str(r[ki] or "").strip()
            if h and kw and h not in out:
                out[h] = kw
    return out


def apollo_first_names() -> dict[str, tuple[str, str]]:
    """host -> (first_name, job_title) for decision makers only."""
    dm = re.compile(r"owner|founder|ceo|president|principal|partner|proprietor|chief", re.I)
    out: dict[str, tuple[str, str]] = {}
    for p in apollo_files():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        hdr = [str(h).strip() if h else "" for h in rows[0]]
        idx = {k: hdr.index(k) for k in ("Company Website", "First Name", "Job Title") if k in hdr}
        if len(idx) < 3:
            continue
        for r in rows[1:]:
            if not r:
                continue
            u = str(r[idx["Company Website"]] or "").strip()
            title = str(r[idx["Job Title"]] or "").strip()
            first = str(r[idx["First Name"]] or "").strip()
            if not u or not first or not dm.search(title):
                continue
            if "://" not in u:
                u = "https://" + u
            h = (urlparse(u).hostname or "").lower()
            h = h[4:] if h.startswith("www.") else h
            if h and h not in out:
                out[h] = (first, title)
    return out


def size_band(products: int, max_price: str) -> str:
    """Qualitative catalogue band. Deliberately not a revenue figure."""
    if not products:
        return "unknown"
    try:
        top = float(max_price or 0)
    except ValueError:
        top = 0
    if products >= 250:
        base = "large catalogue (250+ SKUs)"
    elif products >= 100:
        base = "mid catalogue (100-249)"
    elif products >= 30:
        base = "small catalogue (30-99)"
    else:
        base = "very small catalogue (<30)"
    if top >= 300:
        base += ", premium pricing"
    elif top and top < 40:
        base += ", low ticket"
    return base


def pain_signal(row: dict, email: str) -> str:
    """Human-readable support weakness, strongest signal first."""
    bits = []
    verdict = row.get("Support Verdict", "")
    helpdesk = (row.get("Helpdesk") or "NONE").strip()
    chat = (row.get("Livechat") or "NONE").strip()

    if verdict == "HOT":
        bits.append("No helpdesk, no chat widget")
    elif verdict == "WARM":
        bits.append(f"Chat widget only ({chat}) — no ticketing behind it")
    elif verdict == "COLD":
        bits.append(f"{helpdesk} installed (displacement sell)")

    domain = email.split("@")[-1].lower()
    if domain in FREE_MAIL:
        bits.append(f"support runs on {domain}")
    if row.get("Self Serve Faq") != "yes":
        bits.append("no FAQ/help page")
    if row.get("Has Whatsapp") == "yes":
        bits.append("WhatsApp used as support channel")
    if row.get("Has Phone") == "yes":
        bits.append("phone number published — taking calls too")
    emp = str(row.get("Employees") or "")
    if emp.isdigit() and int(emp) <= 3:
        bits.append(f"team of {emp} — owner is answering tickets")
    return "; ".join(bits)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--xlsx", action="store_true", help="also write an .xlsx copy")
    ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--refresh", action="store_true")
    # Shopify rate-limits /products.json per IP, so most failures are permanent
    # for this run rather than transient. Re-probing them on every rebuild costs
    # minutes and returns nothing, and the classifier needs no network at all.
    ap.add_argument("--skip-probe", action="store_true",
                    help="use the niche cache as-is; do not hit the network")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(SRC)
    ws = wb["Support Leads"]
    hdr = [c.value for c in ws[1]]
    rows = [dict(zip(hdr, r)) for r in ws.iter_rows(min_row=2, values_only=True)]
    shop = [r for r in rows if r.get("Platform") == "Shopify"]
    log(f"→ {len(shop)} Shopify stores of {len(rows)} support leads\n")

    cache = {}
    if CACHE_NICHE.exists() and not args.refresh:
        cache = {r["store"]: r for r in csv.DictReader(CACHE_NICHE.open())}
    todo = [] if args.skip_probe else [
        r["Store"] for r in shop
        if r["Store"] not in cache or cache[r["Store"]].get("probe") in (None, "", "failed")]
    if todo:
        log(f"  probing /products.json on {len(todo)} stores…")
        done = 0
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futs = {pool.submit(fetch_niche, s): s for s in todo}
            for f in as_completed(futs):
                try:
                    cache[futs[f]] = f.result()
                except Exception:
                    cache[futs[f]] = {"store": futs[f]}
                done += 1
                if done % 25 == 0 or done == len(todo):
                    log(f"    {done}/{len(todo)}")
        fields = ["store", "probe", "products", "product_types", "tags", "titles", "min_price", "max_price"]
        with CACHE_NICHE.open("w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
            w.writeheader()
            for k in sorted(cache):
                w.writerow(cache[k])

    kw = apollo_keywords()
    names = apollo_first_names()

    out = []
    for r in shop:
        store = r["Store"]
        email = r["Email"]
        n = cache.get(store, {})

        # Take the most specific answer available, in descending order of trust:
        # the merchant's own taxonomy, then Apollo keywords, then the store name.
        # A bare "Apparel — general" is not worth keeping if a later signal is
        # specific, so each candidate is tested for specificity rather than
        # just for being non-empty.
        candidates = [
            ("products.json", classify(" ".join([n.get("product_types", ""),
                                                 n.get("tags", ""), n.get("titles", "")]))),
            ("apollo keywords", classify(kw.get(store, ""))),
            ("store name", classify(name_signal(r.get("Company", ""), store))),
        ]
        niche, source = "", "unclassified"
        for src, cand in candidates:
            if is_specific(cand):
                niche, source = cand, src
                break
        if not niche:
            fallback = next(((src, c) for src, c in candidates if c), None)
            if fallback:
                source, niche = fallback
            else:
                niche, source = f"{GENERIC} (unconfirmed)", "unclassified"

        first, title = names.get(store, ("", ""))
        products = int(n.get("products") or r.get("Products") or 0)

        flags = []
        if r.get("Format Check") and r["Format Check"] != "ok":
            flags.append(r["Format Check"])
        if r.get("Catch All Risk"):
            flags.append("catch-all domain — verify before send")
        if r.get("Mx") == "RISKY":
            flags.append("MX risky (implicit A record)")
        if r.get("Also In Other List") == "YES":
            flags.append("also in CartRevive list — do not double-send")
        if not first:
            flags.append("no decision-maker name in Apollo")

        out.append({
            "Email": email,
            "Store Name": r.get("Company", ""),
            "Store URL": store,
            "Sub-niche": niche,
            "Pain Signal": pain_signal(r, email),
            "Country": r.get("Country", ""),
            "Owner First Name": first,
            "Owner Title": title,
            "Size Proxy (not revenue)": size_band(products, n.get("max_price", "")),
            "Catalogue SKUs": products or "",
            "Price Range": (f"${n.get('min_price')}-${n.get('max_price')}"
                            if n.get("min_price") else ""),
            "Notes/Flags": "; ".join(flags),
            "Priority": r.get("Priority", ""),
            "Support Verdict": r.get("Support Verdict", ""),
            "Employees": r.get("Employees", ""),
            "City": r.get("City", ""),
            "State": r.get("State", ""),
            "LinkedIn": r.get("Linkedin", ""),
            "Niche Source": source,
            "Source Page": r.get("Source Page", ""),
        })

    out.sort(key=lambda r: (-int(r["Priority"] or 0), r["Store Name"]))
    fields = list(out[0].keys())
    with OUT_CSV.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        w.writerows(out)

    if args.xlsx:
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "Shopify Support Leads"
        ws2.append(fields)
        for c in ws2[1]:
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.font = Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for r in out:
            ws2.append([r.get(f, "") for f in fields])
        for i, f in enumerate(fields, start=1):
            wd = max([len(str(f))] + [len(str(r.get(f, ""))) for r in out])
            ws2.column_dimensions[get_column_letter(i)].width = min(max(wd + 2, 11), 46)
        ws2.freeze_panes = "A2"
        ws2.auto_filter.ref = ws2.dimensions
        wb2.save(OUT_XLSX)

    log(f"\n{'='*70}\n  {len(out)} Shopify support leads → {OUT_CSV.name}"
        + (f" + {OUT_XLSX.name}" if args.xlsx else "") + f"\n{'='*70}\n")
    log("  Sub-niche spread:")
    for nch, c in Counter(r["Sub-niche"] for r in out).most_common(18):
        log(f"    {c:>4}  {nch}")
    log(f"\n  niche source: {dict(Counter(r['Niche Source'] for r in out))}")
    log(f"  owner first name present: {sum(1 for r in out if r['Owner First Name'])}/{len(out)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
