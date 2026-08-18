#!/usr/bin/env python3
"""
One list, ecommerce brands only, every original Apollo column kept.

Why this exists
    build_two_sheets.py splits the pool into two campaign workbooks and only
    carries a hand-picked dozen Apollo fields through to them. Anything else in
    your export — Last Name, Keywords, Company Twitter/Facebook, Company
    Linkedin — was dropped on the floor. This builder passes EVERY column from
    the export through untouched and appends the probe results on the right.

    It also enforces the ecommerce gate that the support list never had. A live
    website with a contact address is not a store; here a row only survives if
    there is positive evidence it sells online.

Ecommerce evidence, strongest first
    1. Shopify confirmed        /cart.js, X-ShopId header or Shopify CDN assets
    2. Known cart platform      WooCommerce, BigCommerce, Magento, PrestaShop…
    3. Catalogue probe          products found on the store's public endpoint

    Wix / Squarespace / WordPress / "unknown" need evidence 3. They host shops
    and brochures alike, so the platform name alone proves nothing. Shopify does
    not need a product count: /products.json is rate-limited per IP and returns
    429 at volume, so an empty catalogue there means "ask later", not "no store".

Rows are NOT deleted for bad deliverability or jurisdiction. NO_MX and outside
US/UK/AU rows stay in the sheet, marked in `MX Verdict` and `Law Risk`, so you
can filter them yourself instead of wondering where they went.

Run after pipeline.py and verify_mx.py:
    python build_ecommerce_list.py
    python build_ecommerce_list.py --all-contacts        # one row per Apollo contact
    python build_ecommerce_list.py --include-no-email    # keep stores with no address
    python build_ecommerce_list.py --only-safe-countries # drop the law-risk rows
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from pathlib import Path
from urllib.parse import urlparse

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA_DIR = Path(os.environ.get("DATA_DIR") or (HERE / "data"))
USED_DIR = Path(os.environ.get("USED_DIR") or (HERE / "usedData"))
LEADS_DIR = Path(os.environ.get("LEADS_DIR") or (HERE / "leads"))
for _d in (DATA_DIR, USED_DIR, LEADS_DIR):
    _d.mkdir(exist_ok=True)

C_PLAT = HERE / "cache_platforms.csv"
C_SUP = HERE / "cache_support.csv"
C_MAIL = HERE / "cache_emails.csv"
C_ENR = HERE / "cache_enriched.csv"
MX = HERE / "verified_emails.csv"

OUT_XLSX = LEADS_DIR / "Ecommerce_Leads.xlsx"
OUT_CSV = LEADS_DIR / "Ecommerce_Leads.csv"

OK_COUNTRIES = {"United States", "United Kingdom", "Australia", "New Zealand", "Ireland"}
DM_RE = re.compile(r"owner|founder|ceo|president|principal|partner|proprietor|chief", re.I)

# Platforms that exist to sell things. Being on one IS the evidence.
CART_PLATFORMS = {
    "shopify", "woocommerce", "bigcommerce", "magento", "prestashop",
    "opencart", "ecwid", "shopware", "volusion", "3dcart", "bigcartel",
    "salesforce commerce cloud", "demandware",
}
# These host stores and brochure sites alike — they need a catalogue to qualify.
AMBIGUOUS = {"wix", "squarespace", "wordpress", "weebly", "webflow", "unknown", ""}


def s(v) -> str:
    return str(v).strip() if v not in (None, "") else ""


def host(u: str) -> str:
    u = s(u)
    if not u:
        return ""
    if "://" not in u:
        u = "https://" + u
    h = (urlparse(u).hostname or "").lower()
    return h[4:] if h.startswith("www.") else h


def int0(v) -> int:
    try:
        return int(float(v or 0))
    except (TypeError, ValueError):
        return 0


def apollo_files() -> list[Path]:
    """Every export, from the inbox AND the archive. Excel lock files skipped."""
    out = []
    for d in (DATA_DIR, USED_DIR):
        for p in sorted(d.glob("*.xlsx")):
            if not p.name.startswith("~$"):
                out.append(p)
    return out


def read(path: Path, key: str = "store") -> dict[str, dict]:
    if not path.exists():
        return {}
    out = {}
    with path.open(newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            k = r.get(key) or r.get("site")
            if k:
                out[k] = r
    return out


def read_mx() -> dict[str, dict]:
    if not MX.exists():
        return {}
    with MX.open(newline="", encoding="utf-8") as fh:
        return {r["email"]: r for r in csv.DictReader(fh) if r.get("email")}


# Contact pages glue phone numbers into addresses. Flag for a human rather than
# auto-correct — guessing an address is worse than eyeballing five rows.
SUSPECT_PATTERNS = [
    (re.compile(r"^[\d\-().]{4,}[a-z]"), "phone number glued to the local part"),
    (re.compile(r"^\d{3,}[a-z]{3,}"), "digits run into words"),
    (re.compile(r"^[a-z]{1,2}\d*$"), "unusually short local part"),
    (re.compile(r"^[a-z]{22,}$"), "two words likely joined"),
]


def format_check(email: str) -> str:
    if "@" not in email:
        return ""
    local = email.split("@")[0].lower()
    for pat, why in SUSPECT_PATTERNS:
        if pat.match(local):
            fixed = re.sub(r"^[\d\-().]+", "", local)
            hint = f" — try {fixed}@{email.split('@')[1]}" if fixed and fixed != local else ""
            return f"REVIEW: {why}{hint}"
    return "ok"


def load_apollo() -> tuple[list[str], list[dict]]:
    """Read every export keeping EVERY column, in the order the files present them.

    Headers are unioned across files so exports with different column sets merge
    without silently dropping the odd one out. Blank header cells become
    `Unnamed N` and are discarded at the end if nothing was ever in them.
    """
    headers: list[str] = []
    seen: set[str] = set()
    rows: list[dict] = []

    for p in apollo_files():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        it = ws.iter_rows(values_only=True)
        try:
            raw = next(it)
        except StopIteration:
            wb.close()
            continue
        hdr = [s(h) or f"Unnamed {i + 1}" for i, h in enumerate(raw)]
        for h in hdr:
            if h not in seen:
                seen.add(h)
                headers.append(h)
        for r in it:
            if not any(c not in (None, "") for c in r):
                continue
            d = {hdr[i]: s(v) for i, v in enumerate(r) if i < len(hdr)}
            d["Source Export"] = p.name
            rows.append(d)
        wb.close()

    headers = [h for h in headers
               if not h.startswith("Unnamed ") or any(r.get(h) for r in rows)]
    return headers, rows


def ecommerce_evidence(plat: dict, products: int, priced: int) -> str:
    """Positive proof this domain sells online, or "" if there is none."""
    platform = s(plat.get("platform"))
    low = platform.lower()
    if plat.get("is_shopify") == "yes":
        sig = s(plat.get("signal")) or "Shopify signals"
        return f"Shopify confirmed ({sig})"
    if low in CART_PLATFORMS:
        return f"{platform} storefront"
    if products > 0:
        where = f"{products} products"
        if priced:
            where += f", {priced} priced"
        return f"catalogue probe — {where}"
    return ""


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--all-contacts", action="store_true",
                    help="one row per Apollo contact instead of one row per store")
    ap.add_argument("--include-no-email", action="store_true",
                    help="keep qualifying stores even with no scraped address")
    ap.add_argument("--only-safe-countries", action="store_true",
                    help="drop rows outside US/UK/AU/NZ/IE instead of flagging them")
    ap.add_argument("--csv-only", action="store_true", help="skip the .xlsx")
    args = ap.parse_args()

    if not C_PLAT.exists():
        print(f"! {C_PLAT.name} missing — run pipeline.py first", file=sys.stderr)
        return 1
    if not MX.exists():
        print(f"! {MX.name} missing — MX columns will read UNCHECKED.\n"
              f"  Run: python verify_mx.py {C_MAIL.name} -o {MX.name}", file=sys.stderr)

    plats, sups, mails, enrs, mxs = (read(C_PLAT), read(C_SUP), read(C_MAIL),
                                     read(C_ENR), read_mx())
    headers, apollo = load_apollo()
    if not apollo:
        print(f"! no exports found in {DATA_DIR.name}/ or {USED_DIR.name}/", file=sys.stderr)
        return 1

    site_col = next((h for h in headers if h.lower() in
                     ("company website", "website", "company domain")), None)
    if not site_col:
        print("! no 'Company Website' column in the exports", file=sys.stderr)
        return 1

    # Group contacts by store so we can keep one row each and still report the rest.
    by_store: dict[str, list[dict]] = {}
    for r in apollo:
        h = host(r.get(site_col, ""))
        if h:
            by_store.setdefault(h, []).append(r)

    out: list[dict] = []
    skipped_not_ecom = skipped_no_email = skipped_law = 0

    for h, contacts in sorted(by_store.items()):
        plat = plats.get(h, {})
        sp = sups.get(h, {})
        ml = mails.get(h, {})
        en = enrs.get(h, {})

        products = max(int0(sp.get("products")), int0(en.get("products")))
        priced = int0(en.get("priced"))
        evidence = ecommerce_evidence(plat, products, priced)
        if not evidence:
            skipped_not_ecom += 1
            continue

        email = s(ml.get("email"))
        if not email and not args.include_no_email:
            skipped_no_email += 1
            continue

        # Decision-makers first, then whoever has the fuller record.
        contacts = sorted(
            contacts,
            key=lambda c: (bool(DM_RE.search(s(c.get("Job Title")))),
                           sum(1 for v in c.values() if v)),
            reverse=True)
        chosen = contacts if args.all_contacts else contacts[:1]

        mx = mxs.get(email, {})
        sup_verdict = s(sp.get("verdict")) or "unknown"
        stack = s(sp.get("helpdesk")) or s(sp.get("livechat")) or "NONE — owner is doing it"

        for rank, person in enumerate(chosen):
            country = s(person.get("Company Country")) or s(person.get("Country"))
            law_risk = ("" if country in OK_COUNTRIES
                        else ("country unknown — verify before sending" if not country
                              else f"outside US/UK/AU/NZ/IE — {country} consent rules apply"))
            if law_risk and args.only_safe_countries:
                skipped_law += 1
                continue

            is_dm = bool(DM_RE.search(s(person.get("Job Title"))))
            emp = int0(person.get("Employees"))
            score = {"HOT": 40, "WARM": 25, "unknown": 15, "COLD": 5}.get(sup_verdict, 0)
            score += 25 if emp and emp <= 3 else (15 if emp and emp <= 6 else 0)
            score += 20 if is_dm else 0
            score += min(products // 20, 15)
            score += 10 if en.get("verdict") == "DTC" else 0

            others = [s(c.get("First Name")) + " " + s(c.get("Last Name"))
                      for i, c in enumerate(contacts) if i != rank]
            others = [o.strip() for o in others if o.strip()]

            row = {k: person.get(k, "") for k in headers}
            row.update({
                "Store Domain": h,
                "Ecommerce Evidence": evidence,
                "Scraped Email": email,
                "Email Type": s(ml.get("email_type")),
                "Email Source Page": s(ml.get("source_url")),
                "Email Format Check": format_check(email),
                "MX Verdict": s(mx.get("verdict")) or ("UNCHECKED" if email else ""),
                "MX Provider": s(mx.get("mx_provider")),
                "Catch All Risk": s(mx.get("catch_all_risk")),
                "SPF": s(mx.get("spf")),
                "DMARC": s(mx.get("dmarc")),
                "Platform": s(plat.get("platform")) or "unknown",
                "Products": products or "",
                "Priced Products": priced or "",
                "Price Range": (f"{en.get('min_price', '')}–{en.get('max_price', '')}"
                                if en.get("min_price") else ""),
                "Currency": s(en.get("currency")),
                "DTC Verdict": s(en.get("verdict")),
                "B2B Flags": s(en.get("b2b_flags")),
                "Marketing Tools": s(en.get("marketing")) or "none detected",
                "Support Verdict": sup_verdict,
                "Helpdesk": s(sp.get("helpdesk")) or "NONE",
                "Live Chat": s(sp.get("livechat")) or "NONE",
                "Support Stack": stack,
                "Self Serve FAQ": s(sp.get("self_serve")),
                "Has Phone": s(sp.get("phone")),
                "Has WhatsApp": s(sp.get("whatsapp")),
                "Decision Maker": "YES" if is_dm else "no",
                "Law Risk": law_risk,
                "Priority": score,
                "Other Contacts At Store": "; ".join(others),
            })
            out.append(row)

    out.sort(key=lambda r: (-r["Priority"], r["Store Domain"]))

    extra = ["Store Domain", "Ecommerce Evidence", "Priority", "Decision Maker",
             "Scraped Email", "Email Type", "Email Format Check", "Email Source Page",
             "MX Verdict", "MX Provider", "Catch All Risk", "SPF", "DMARC",
             "Platform", "Products", "Priced Products", "Price Range", "Currency",
             "DTC Verdict", "B2B Flags", "Marketing Tools",
             "Support Verdict", "Helpdesk", "Live Chat", "Support Stack",
             "Self Serve FAQ", "Has Phone", "Has WhatsApp",
             "Law Risk", "Other Contacts At Store", "Source Export"]
    # Original columns first, in export order, then everything the probes added.
    fields = headers + [c for c in extra if c not in headers]

    with OUT_CSV.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        for r in out:
            w.writerow(r)

    if not args.csv_only:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ecommerce Leads"
        ws.append(fields)
        for c in ws[1]:
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.font = Font(bold=True, color="FFFFFF", size=11)
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for r in out:
            ws.append([r.get(f, "") for f in fields])
        # Tint the columns the probes added so the Apollo originals stay obvious.
        first_extra = len(headers) + 1
        tint = PatternFill("solid", fgColor="EAF1FB")
        for col in range(first_extra, len(fields) + 1):
            for cell in ws[get_column_letter(col)][1:]:
                cell.fill = tint
        for j, f in enumerate(fields, start=1):
            width = max([len(str(f))] + [len(str(r.get(f, ""))) for r in out] or [10])
            ws.column_dimensions[get_column_letter(j)].width = min(max(width + 2, 10), 48)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(OUT_XLSX)

    mailable = sum(1 for r in out if r["MX Verdict"] not in ("NO_MX", "BAD_SYNTAX", ""))
    flagged = sum(1 for r in out if r["Law Risk"])
    print(f"\n{'=' * 70}")
    print(f"  {len(out)} ecommerce leads → {OUT_CSV.name}"
          + ("" if args.csv_only else f" + {OUT_XLSX.name}"))
    print(f"  {len(headers)} original Apollo columns preserved, "
          f"{len(fields) - len(headers)} probe columns appended")
    print(f"  {mailable} pass DNS · {flagged} flagged Law Risk (kept, not dropped)")
    print(f"  skipped: {skipped_not_ecom} not ecommerce, {skipped_no_email} no email"
          + (f", {skipped_law} outside safe countries" if args.only_safe_countries else ""))
    print(f"{'=' * 70}\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
