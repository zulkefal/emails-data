#!/usr/bin/env python3
"""
Build the master outreach workbook, scoring every store for BOTH offers.

The two offers qualify differently, and a store can pass one and fail the other:

  CartRevive (Shopify app)      needs: Shopify + real DTC catalogue + an email.
                                A Wix store can never install it.
  Customer support (service)    needs: alive + an email + support pain.
                                Platform-agnostic. The best lead has no helpdesk
                                software and a 1-3 person team, because that means
                                the owner is answering tickets personally.

Output: CartRevive_Master_Leads.xlsx
  Pitch Both        both offers qualify — highest value per conversation
  CartRevive Only   Shopify DTC, but support is already handled
  Support Only      wrong platform or not DTC, but real support pain
  Hold - Law Risk   qualifies, but outside US/UK/AU cold-email rules
  Rejected          dead site or no reachable email
  All Sites         complete probe record

Priority scores are per offer, so each sheet sorts by the score that matters there.
"""

from __future__ import annotations

import csv
import os
import re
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

# pipeline.py overrides this; the default covers a standalone run.
APOLLO = apollo_files()
PLATFORMS = [HERE / "platforms.csv", HERE / "platforms2.csv"]
LEADS = [HERE / "cartrevive_leads.csv", HERE / "leads2.csv",
         HERE / "leads_nonshopify.csv", HERE / "leads_fix.csv"]
ENRICHED = HERE / "enriched.csv"
SUPPORT = HERE / "support_stack.csv"
OUT = LEADS_DIR / "CartRevive_Master_Leads.xlsx"

# CAN-SPAM (US) and PECR (UK) permit B2B cold email with a working opt-out.
# Canada's CASL is consent-first and the EU needs a legitimate-interest basis.
OK_COUNTRIES = {"United States", "United Kingdom", "Australia", "New Zealand", "Ireland"}
DM_RE = re.compile(r"owner|founder|ceo|president|principal|partner|proprietor|chief", re.I)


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


def load(paths, keys=("store", "site"), prefer_last=False):
    """Merge CSVs keyed by store/site.

    prefer_last is for the lead files: they are listed oldest-first and a later
    file is a correction re-run, so any later row that carries an email must win.
    """
    out: dict[str, dict] = {}
    for p in paths:
        if not p.exists():
            continue
        for r in csv.DictReader(p.open()):
            k = next((r[k] for k in keys if r.get(k)), None)
            if not k:
                continue
            if k not in out:
                out[k] = r
            elif r.get("email") and (prefer_last or not out[k].get("email")):
                out[k] = r
    return out


def load_people():
    out = []
    for p in APOLLO:
        if not p.exists():
            continue
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        hdr = [s(h) for h in rows[0]]
        for r in rows[1:]:
            if any(r):
                d = dict(zip(hdr, r))
                d["_host"] = host(s(d.get("Company Website")))
                out.append(d)
    return out


def int_or0(v) -> int:
    try:
        return int(v or 0)
    except (TypeError, ValueError):
        return 0


def main() -> int:
    platforms, leads = load(PLATFORMS), load(LEADS, prefer_last=True)
    enriched, support = load([ENRICHED]), load([SUPPORT])
    people = load_people()

    best: dict[str, dict] = {}
    for p in people:
        h = p["_host"]
        if not h:
            continue
        title = s(p.get("Job Title"))
        # Jurisdiction follows the BUSINESS, not the individual. Apollo lists
        # offshore staff against US companies, and scoring the person's country
        # wrongly disqualifies the whole store.
        company_country = s(p.get("Company Country"))
        person_country = s(p.get("Country"))
        cand = {
            "contact_name": s(p.get("Full Name")), "job_title": title,
            "is_dm": bool(DM_RE.search(title)), "company": s(p.get("Company Name")),
            "country": company_country or person_country,
            "person_country": person_country,
            "city": s(p.get("Company City")) or s(p.get("City")),
            "employees": s(p.get("Employees")), "linkedin": s(p.get("Linkedin Url")),
        }
        cur = best.get(h)
        if cur is None:
            best[h] = cand
            continue
        # Prefer a decision maker; among equals prefer one based in the same
        # country as the business, since that is who a US buyer expects to hear from.
        def rank(c):
            return (c["is_dm"], c["person_country"] == c["country"])
        if rank(cand) > rank(cur):
            best[h] = cand
        elif cand["country"] and not cur["country"]:
            best[h] = {**cur, "country": cand["country"]}

    both, cr_only, sup_only, hold, rejected, allsites = [], [], [], [], [], []

    for h, per in sorted(best.items()):
        plat, lead = platforms.get(h, {}), leads.get(h, {})
        enr, sup = enriched.get(h, {}), support.get(h, {})

        platform = plat.get("platform", "unknown")
        email = lead.get("email", "")
        dtc = enr.get("verdict", "")
        sup_verdict = sup.get("verdict", "unreachable")
        stack = sup.get("helpdesk") or sup.get("livechat") or ""
        products = int_or0(sup.get("products") or enr.get("products"))
        emp = int_or0(per["employees"])

        allsites.append({
            "store": h, "company": per["company"], "platform": platform,
            "dtc_verdict": dtc, "support_verdict": sup_verdict, "support_stack": stack or "none",
            "products": products or "", "email": email, "employees": per["employees"],
            "country": per["country"], "notes": sup.get("notes") or plat.get("notes", ""),
        })

        # Two probes reach each site independently and they don't always agree —
        # a store can serve /cart.js while blocking the homepage fetch. Treat the
        # site as alive if EITHER got through, or a whole cohort of live stores
        # gets discarded on one probe's timeout.
        sup_ok = sup_verdict in {"HOT", "WARM", "COLD"}
        plat_ok = plat.get("is_shopify") == "yes" or (
            plat.get("http_status", "").isdigit() and 200 <= int(plat["http_status"]) < 400
        )
        if not sup_ok and not plat_ok:
            rejected.append({**per, "store": h, "platform": platform,
                             "reason": f"site down — {sup.get('notes') or plat.get('notes') or 'unreachable'}"})
            continue
        if not sup_ok:
            # Reachable, but the support probe was blocked: don't claim to know
            # the stack. Score it below WARM so it never outranks a verified HOT.
            sup_verdict = "unknown"
            stack = "unknown — homepage probe blocked"
        if not email:
            rejected.append({**per, "store": h, "platform": platform,
                             "reason": "no public email found"})
            continue

        cr_fit = plat.get("is_shopify") == "yes" and dtc == "DTC"
        cr_reason = ("qualifies" if cr_fit else
                     f"not Shopify ({platform})" if plat.get("is_shopify") != "yes" else
                     f"not DTC ({dtc or 'unknown'})")

        # Support scoring: no helpdesk and a tiny team is the sharpest pain.
        sup_score = {"HOT": 40, "WARM": 25, "unknown": 15, "COLD": 5}.get(sup_verdict, 0)
        if emp and emp <= 3:
            sup_score += 25
        elif emp and emp <= 6:
            sup_score += 15
        sup_score += 20 if per["is_dm"] else 0
        sup_score += min(products // 20, 15)

        cr_score = 0
        if cr_fit:
            cr_score = 40 if per["is_dm"] else 0
            cr_score += 30 if not enr.get("marketing") else 20
            cr_score += min(products // 10, 20)
            cr_score += 10 if lead.get("email_type", "").startswith("named") else 0

        row = {
            "support_priority": sup_score,
            "cartrevive_priority": cr_score,
            "store": h, "email": email, "email_type": lead.get("email_type", ""),
            "company": per["company"], "contact_name": per["contact_name"],
            "job_title": per["job_title"], "decision_maker": "YES" if per["is_dm"] else "no",
            "platform": platform, "products": products or "",
            "employees": per["employees"], "support_verdict": sup_verdict,
            "support_stack": stack or "NONE — owner is doing it",
            "cartrevive_fit": cr_reason,
            "email_tool": enr.get("marketing") or "none",
            "city": per["city"], "country": per["country"],
            "linkedin": per["linkedin"], "source_page": lead.get("source_url", ""),
        }

        if per["country"] and per["country"] not in OK_COUNTRIES:
            row["reason"] = f"cold-email law risk — {per['country']}"
            hold.append(row)
        elif cr_fit and sup_verdict in {"HOT", "WARM", "unknown"}:
            row["recommended_pitch"] = "BOTH — lead with CartRevive, upsell support"
            both.append(row)
        elif cr_fit:
            row["recommended_pitch"] = "CartRevive only (support already handled)"
            cr_only.append(row)
        else:
            row["recommended_pitch"] = f"Support only ({cr_reason})"
            sup_only.append(row)

    both.sort(key=lambda r: (-(r["cartrevive_priority"] + r["support_priority"]), r["store"]))
    cr_only.sort(key=lambda r: (-r["cartrevive_priority"], r["store"]))
    sup_only.sort(key=lambda r: (-r["support_priority"], r["store"]))
    hold.sort(key=lambda r: r["store"])
    rejected.sort(key=lambda r: (r["reason"], r["store"]))

    wb = openpyxl.Workbook()
    fills = {
        "Pitch Both": "C6E0B4", "CartRevive Only": "DDEBF7",
        "Support Only": "FFF2CC", "Hold - Law Risk": "FCE4D6",
        "Rejected": "F2F2F2", "All Sites": "FFFFFF",
    }

    def sheet(name, rows, fields, first=False):
        ws = wb.active if first else wb.create_sheet()
        ws.title = name
        ws.append([f.replace("_", " ").title() for f in fields])
        for c in ws[1]:
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.font = Font(bold=True, color="FFFFFF", size=11)
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for r in rows:
            ws.append([r.get(f, "") for f in fields])
        tint = fills.get(name)
        if tint and tint != "FFFFFF":
            for row in ws.iter_rows(min_row=2, max_col=1):
                for c in row:
                    c.fill = PatternFill("solid", fgColor=tint)
        for i, f in enumerate(fields, start=1):
            w = max([len(str(f))] + [len(str(r.get(f, ""))) for r in rows] or [10])
            ws.column_dimensions[get_column_letter(i)].width = min(max(w + 2, 11), 44)
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions

    PITCH = ["recommended_pitch", "support_priority", "cartrevive_priority", "store", "email",
             "company", "contact_name", "job_title", "decision_maker", "platform", "products",
             "employees", "support_verdict", "support_stack", "email_tool", "cartrevive_fit",
             "city", "country", "linkedin", "source_page"]
    SUP = ["support_priority", "store", "email", "company", "contact_name", "job_title",
           "decision_maker", "platform", "products", "employees", "support_verdict",
           "support_stack", "cartrevive_fit", "recommended_pitch", "country", "linkedin", "source_page"]

    sheet("Pitch Both", both, PITCH, first=True)
    sheet("CartRevive Only", cr_only, PITCH)
    sheet("Support Only", sup_only, SUP)
    sheet("Hold - Law Risk", hold, SUP + ["reason"])
    sheet("Rejected", rejected, ["store", "company", "reason", "platform",
                                 "contact_name", "job_title", "country", "employees"])
    sheet("All Sites", allsites, ["store", "company", "platform", "dtc_verdict",
                                  "support_verdict", "support_stack", "products", "email",
                                  "employees", "country", "notes"])
    wb.save(OUT)

    tot = len(both) + len(cr_only) + len(sup_only)
    print(f"\n{'='*94}")
    print(f"  MAILABLE: {tot}   |   Both: {len(both)}   CartRevive only: {len(cr_only)}   "
          f"Support only: {len(sup_only)}   Hold: {len(hold)}   Rejected: {len(rejected)}")
    print(f"  → {OUT.name}")
    print("=" * 94)

    for title, rows, key in (("PITCH BOTH", both, None),
                             ("CARTREVIVE ONLY", cr_only, "cartrevive_priority"),
                             ("SUPPORT ONLY", sup_only, "support_priority")):
        if not rows:
            continue
        print(f"\n── {title} ({len(rows)}) ──")
        print(f"{'SUP':<5}{'CR':<5}{'EMAIL':<38}{'COMPANY':<24}{'EMP':<5}{'PLATFORM':<13}SUPPORT STACK")
        print("-" * 118)
        for r in rows:
            print(f"{r['support_priority']:<5}{r['cartrevive_priority']:<5}{r['email'][:37]:<38}"
                  f"{r['company'][:23]:<24}{r['employees']:<5}{r['platform'][:12]:<13}{r['support_stack']}")

    print(f"\n── REJECTED ({len(rejected)}) ──")
    for reason, n in Counter(r["reason"].split(" — ")[0] for r in rejected).most_common():
        print(f"  {n:>2}x  {reason}")
    if hold:
        print(f"\n── HELD ({len(hold)}) ──")
        for r in hold:
            print(f"  {r['store']:<30}{r['country']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
