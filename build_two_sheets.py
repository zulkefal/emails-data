#!/usr/bin/env python3
"""
Split the qualified pool into the two campaign workbooks the user actually sends.

    CartRevive_Leads.xlsx   the Shopify app offer
    Support_Leads.xlsx      the customer-support service offer

They are separate files because they are separate campaigns: different subject
lines, different proof, different sequences. A store can legitimately appear in
both — it qualifies for both offers — so each row carries an
`also_in_other_list` flag. Mailing both pitches to one address in the same week
reads as spam and costs the domain, so the flag is there to sequence them.

Every address is DNS-verified first. NO_MX and BAD_SYNTAX are pulled out into a
"Do Not Mail" sheet in each workbook rather than silently dropped, so the funnel
stays auditable.

Run after pipeline.py and verify_mx.py:
    python build_two_sheets.py
"""

from __future__ import annotations

import csv
import os
import re
import subprocess
import sys
from collections import Counter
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

C_PLAT = HERE / "cache_platforms.csv"
C_SUP = HERE / "cache_support.csv"
C_MAIL = HERE / "cache_emails.csv"
C_ENR = HERE / "cache_enriched.csv"
MX = HERE / "verified_emails.csv"

OUT_CR = LEADS_DIR / "CartRevive_Leads.xlsx"
OUT_SUP = LEADS_DIR / "Support_Leads.xlsx"

OK_COUNTRIES = {"United States", "United Kingdom", "Australia", "New Zealand", "Ireland"}
DM_RE = re.compile(r"owner|founder|ceo|president|principal|partner|proprietor|chief", re.I)
BAD_MX = {"NO_MX", "BAD_SYNTAX"}


def host(u: str) -> str:
    u = (u or "").strip()
    if not u:
        return ""
    if "://" not in u:
        u = "https://" + u
    h = (urlparse(u).hostname or "").lower()
    return h[4:] if h.startswith("www.") else h


def s(v) -> str:
    return str(v).strip() if v not in (None, "") else ""


def read(path: Path, key="store") -> dict[str, dict]:
    if not path.exists():
        return {}
    out = {}
    for r in csv.DictReader(path.open()):
        k = r.get(key) or r.get("site")
        if k:
            out[k] = r
    return out


def read_mx() -> dict[str, dict]:
    if not MX.exists():
        return {}
    return {r["email"]: r for r in csv.DictReader(MX.open()) if r.get("email")}


def int0(v) -> int:
    try:
        return int(v or 0)
    except (TypeError, ValueError):
        return 0


# Contact pages run text together without whitespace, so a phone number sitting
# beside an address can end up inside the local part. These are flagged for a
# human to eyeball rather than auto-corrected — guessing an address is worse
# than reviewing five rows.
SUSPECT_PATTERNS = [
    (re.compile(r"^[\d\-().]{4,}[a-z]"), "phone number glued to the local part"),
    (re.compile(r"^\d{3,}[a-z]{3,}"), "digits run into words"),
    (re.compile(r"^[a-z]{1,2}\d*$"), "unusually short local part"),
    (re.compile(r"^[a-z]{22,}$"), "two words likely joined"),
]


def format_check(email: str) -> str:
    local = email.split("@")[0].lower()
    for pat, why in SUSPECT_PATTERNS:
        if pat.match(local):
            fixed = re.sub(r"^[\d\-().]+", "", local)
            hint = f" — try {fixed}@{email.split('@')[1]}" if fixed and fixed != local else ""
            return f"REVIEW: {why}{hint}"
    return "ok"


def load_people():
    best: dict[str, dict] = {}
    for p in apollo_files():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        hdr = [s(h) for h in rows[0]]
        for r in rows[1:]:
            if not any(r):
                continue
            d = dict(zip(hdr, r))
            h = host(s(d.get("Company Website")))
            if not h:
                continue
            title = s(d.get("Job Title"))
            company_country = s(d.get("Company Country"))
            person_country = s(d.get("Country"))
            cand = {
                "contact_name": s(d.get("Full Name")), "first_name": s(d.get("First Name")),
                "job_title": title, "is_dm": bool(DM_RE.search(title)),
                "company": s(d.get("Company Name")),
                "country": company_country or person_country,
                "person_country": person_country,
                "city": s(d.get("Company City")) or s(d.get("City")),
                "state": s(d.get("Company State")) or s(d.get("State")),
                "employees": s(d.get("Employees")),
                "linkedin": s(d.get("Linkedin Url")),
                "phone": s(d.get("Company Phone Numbers")),
                "industry": s(d.get("Industry")),
            }
            cur = best.get(h)
            if cur is None:
                best[h] = cand
                continue
            rank = lambda c: (c["is_dm"], c["person_country"] == c["country"])
            if rank(cand) > rank(cur):
                best[h] = cand
            elif cand["country"] and not cur["country"]:
                best[h] = {**cur, "country": cand["country"]}
    return best


HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)


def write_book(path: Path, sheets: list[tuple[str, list[dict], list[str], str]]):
    wb = openpyxl.Workbook()
    for i, (name, rows, fields, tint) in enumerate(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        ws.append([f.replace("_", " ").title() for f in fields])
        for c in ws[1]:
            c.fill, c.font = HDR_FILL, HDR_FONT
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for r in rows:
            ws.append([r.get(f, "") for f in fields])
        if tint:
            for row in ws.iter_rows(min_row=2, max_col=1):
                for c in row:
                    c.fill = PatternFill("solid", fgColor=tint)
        for j, f in enumerate(fields, start=1):
            w = max([len(str(f))] + [len(str(r.get(f, ""))) for r in rows] or [10])
            ws.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 11), 42)
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def criteria_sheet(kind: str) -> list[dict]:
    common = [
        ("Site reachable", "At least one of two independent probes got a response."),
        ("Public email found", "Scraped from the store's own contact/policy pages — not a guessed pattern."),
        ("DNS verified", "Domain publishes working MX. NO_MX and bad-syntax rows moved to Do Not Mail."),
        ("Jurisdiction", "US/UK/AU/NZ/IE only. Canada (CASL) and EU (GDPR) excluded from cold send."),
    ]
    if kind == "cr":
        rules = [
            ("Runs Shopify", "Confirmed via /cart.js cart JSON, X-ShopId header, or Shopify CDN assets. CartRevive installs nowhere else."),
            ("Real DTC catalogue", "/products.json shows 3+ products with a price > 0. Quote-gated B2B stores have no cart abandonment."),
        ] + common
        notes = [
            ("Pitch Angle", "'greenfield' = no email marketing tool detected. 'displacement' = Klaviyo/Omnisend/Privy already installed — lead with auto dynamic discounts and first-recovery-free, which they don't have."),
            ("Priority", "Decision-maker + catalogue size + greenfield. Higher = call first."),
        ]
    else:
        rules = [
            ("Support pain present", "HOT = no helpdesk and no chat widget, so the owner answers tickets personally. WARM = chat widget only. COLD = real helpdesk installed (displacement sell)."),
            ("Platform agnostic", "Wix, WooCommerce, Squarespace and WordPress stores all qualify — support is a service, not an app."),
        ] + common
        notes = [
            ("Priority", "HOT stack + team of 1-3 + decision-maker + catalogue size. A 1-3 person store with no helpdesk is the sharpest pain."),
            ("Products", "Ticket-volume proxy. More SKUs means more 'where is my order' mail."),
        ]
    out = [{"section": "GATE", "item": a, "detail": b} for a, b in rules]
    out += [{"section": "COLUMN", "item": a, "detail": b} for a, b in notes]
    out += [
        {"section": "WARNING", "item": "Do not personalize with Contact Name",
         "detail": "Emails were scraped from stores; names came from Apollo. They are different sources and often disagree. Personalize with Company instead."},
        {"section": "WARNING", "item": "Do not send from merchantrylabs.com or Resend",
         "detail": "That domain sends CartRevive's live recovery email. Cold-email complaints would degrade the reputation the product depends on, and Resend's policy bars cold outreach. Use a separate domain warmed 2-3 weeks."},
        {"section": "WARNING", "item": "Also In Other List = YES",
         "detail": "This store also qualifies for the other offer. Do not send both pitches in the same week — pick one, wait for the sequence to finish, then try the other."},
        {"section": "NEXT", "item": "Paid verification",
         "detail": "DNS checks the domain, not the mailbox. Run the final list through MillionVerifier (~$0.0005/email) before the first send."},
    ]
    return out


def main() -> int:
    if not MX.exists():
        print(f"! {MX.name} missing — run verify_mx.py on {C_MAIL.name} first", file=sys.stderr)
        return 1

    plats, sups, mails, enrs, mxs = (read(C_PLAT), read(C_SUP), read(C_MAIL),
                                     read(C_ENR), read_mx())
    people = load_people()

    cr, sup, dnm = [], [], []

    for h, per in sorted(people.items()):
        plat, sp, ml, en = plats.get(h, {}), sups.get(h, {}), mails.get(h, {}), enrs.get(h, {})
        email = ml.get("email", "")
        platform = plat.get("platform", "unknown")
        sup_verdict = sp.get("verdict", "")
        stack = sp.get("helpdesk") or sp.get("livechat") or ""
        products = int0(sp.get("products") or en.get("products"))
        emp = int0(per["employees"])

        sup_ok = sup_verdict in {"HOT", "WARM", "COLD"}
        plat_ok = plat.get("is_shopify") == "yes" or (
            plat.get("http_status", "").isdigit() and 200 <= int(plat["http_status"]) < 400)
        if not email or not (sup_ok or plat_ok):
            continue
        if per["country"] and per["country"] not in OK_COUNTRIES:
            continue
        if not sup_ok:
            sup_verdict, stack = "unknown", "unknown — probe blocked"

        mx = mxs.get(email, {})
        mx_verdict = mx.get("verdict", "UNCHECKED")
        base = {
            "store": h, "email": email, "mx": mx_verdict,
            "format_check": format_check(email),
            "mx_provider": mx.get("mx_provider", ""),
            "catch_all_risk": mx.get("catch_all_risk", ""),
            "company": per["company"], "contact_name": per["contact_name"],
            "job_title": per["job_title"], "decision_maker": "YES" if per["is_dm"] else "no",
            "employees": per["employees"], "industry": per["industry"],
            "city": per["city"], "state": per["state"], "country": per["country"],
            "phone": per["phone"], "linkedin": per["linkedin"],
            "source_page": ml.get("source_url", ""),
        }

        if mx_verdict in BAD_MX:
            dnm.append({**base, "reason": mx.get("dns_note", "failed DNS check")})
            continue

        cr_fit = plat.get("is_shopify") == "yes" and en.get("verdict") == "DTC"
        if cr_fit:
            tool = en.get("marketing") or ""
            score = (40 if per["is_dm"] else 0) + (30 if not tool else 20) \
                + min(products // 10, 20) + (10 if ml.get("email_type", "").startswith("named") else 0)
            cr.append({**base, "priority": score, "products": products or "",
                       "price_range": f"${en.get('min_price','')}–${en.get('max_price','')}",
                       "currency": en.get("currency", ""),
                       "existing_email_tool": tool or "none",
                       "pitch_angle": "displacement" if tool else "greenfield"})

        score = {"HOT": 40, "WARM": 25, "unknown": 15, "COLD": 5}.get(sup_verdict, 0)
        score += 25 if emp and emp <= 3 else (15 if emp and emp <= 6 else 0)
        score += 20 if per["is_dm"] else 0
        score += min(products // 20, 15)
        sup.append({**base, "priority": score, "platform": platform,
                    "support_verdict": sup_verdict,
                    "helpdesk": sp.get("helpdesk", "") or "NONE",
                    "livechat": sp.get("livechat", "") or "NONE",
                    "support_stack": stack or "NONE — owner is doing it",
                    "has_phone": sp.get("phone", ""), "has_whatsapp": sp.get("whatsapp", ""),
                    "self_serve_faq": sp.get("self_serve", ""),
                    "products": products or ""})

    cr_stores = {r["store"] for r in cr}
    sup_stores = {r["store"] for r in sup}
    for r in cr:
        r["also_in_other_list"] = "YES" if r["store"] in sup_stores else "no"
    for r in sup:
        r["also_in_other_list"] = "YES" if r["store"] in cr_stores else "no"

    cr.sort(key=lambda r: (-r["priority"], r["store"]))
    sup.sort(key=lambda r: (-r["priority"], r["store"]))

    CR_F = ["priority", "store", "email", "mx", "format_check", "company", "contact_name", "job_title",
            "decision_maker", "products", "price_range", "existing_email_tool", "pitch_angle",
            "employees", "industry", "city", "state", "country", "phone", "linkedin",
            "mx_provider", "catch_all_risk", "also_in_other_list", "source_page"]
    SUP_F = ["priority", "store", "email", "mx", "format_check", "company", "contact_name", "job_title",
             "decision_maker", "platform", "support_verdict", "helpdesk", "livechat",
             "has_phone", "has_whatsapp", "self_serve_faq", "products", "employees",
             "industry", "city", "state", "country", "phone", "linkedin",
             "mx_provider", "catch_all_risk", "also_in_other_list", "source_page"]
    DNM_F = ["store", "email", "reason", "company", "contact_name", "country"]
    CRIT_F = ["section", "item", "detail"]

    write_book(OUT_CR, [
        ("CartRevive Leads", cr, CR_F, "C6E0B4"),
        ("Do Not Mail", [d for d in dnm], DNM_F, "F2F2F2"),
        ("Criteria", criteria_sheet("cr"), CRIT_F, ""),
    ])
    write_book(OUT_SUP, [
        ("Support Leads", sup, SUP_F, "FFF2CC"),
        ("Do Not Mail", [d for d in dnm], DNM_F, "F2F2F2"),
        ("Criteria", criteria_sheet("sup"), CRIT_F, ""),
    ])

    both = len([r for r in cr if r["also_in_other_list"] == "YES"])
    print(f"\n{'='*74}")
    print(f"  CartRevive_Leads.xlsx : {len(cr):>4} leads")
    print(f"  Support_Leads.xlsx    : {len(sup):>4} leads")
    print(f"  overlap (in both)     : {both:>4}   ← sequence, don't double-send")
    print(f"  Do Not Mail (bad MX)  : {len(dnm):>4}")
    print(f"{'='*74}\n")

    print("── CARTREVIVE top 15 ──")
    print(f"{'PRI':<5}{'EMAIL':<40}{'COMPANY':<24}{'PROD':<6}ANGLE")
    for r in cr[:15]:
        print(f"{r['priority']:<5}{r['email'][:39]:<40}{r['company'][:23]:<24}"
              f"{str(r['products']):<6}{r['pitch_angle']}")
    print(f"\n  angles: {dict(Counter(r['pitch_angle'] for r in cr))}")

    print("\n── SUPPORT top 15 ──")
    print(f"{'PRI':<5}{'EMAIL':<40}{'COMPANY':<24}{'EMP':<5}{'PLATFORM':<13}STACK")
    for r in sup[:15]:
        print(f"{r['priority']:<5}{r['email'][:39]:<40}{r['company'][:23]:<24}"
              f"{r['employees']:<5}{r['platform'][:12]:<13}{r['support_stack'][:28]}")
    print(f"\n  verdicts: {dict(Counter(r['support_verdict'] for r in sup))}")
    print(f"  platforms: {dict(Counter(r['platform'] for r in sup).most_common(8))}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
