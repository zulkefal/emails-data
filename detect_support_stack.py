#!/usr/bin/env python3
"""
Support-stack detector — qualifies stores for a customer-support services pitch.

Different question from the CartRevive one. Platform no longer matters; what
matters is whether this store is drowning in support work and has nobody
handling it. The strongest lead is a 1-3 person team with a real catalogue, a
role inbox the owner reads personally, and no helpdesk software at all.

Signals per store, all read from the live homepage:
  helpdesk      Gorgias / Zendesk / Re:amaze / Freshdesk / Help Scout / Richpanel
  livechat      Intercom / Tidio / Crisp / Tawk.to / LiveChat / Shopify Inbox / Drift
  self_serve    FAQ or help-centre page present
  channels      phone number / WhatsApp / contact form on the page
  hours         advertises support hours or response-time promise
  volume_proxy  product count (Shopify/Woo public endpoints when exposed)

verdict:
  HOT      no helpdesk AND no live chat  → nobody is managing tickets, greenfield
  WARM     live chat only                → a widget, but no ticketing behind it
  COLD     real helpdesk installed       → already paying someone, displacement sell

Usage:
    python3 detect_support_stack.py sites.txt -o support_stack.csv
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

import requests

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

# Full ticketing systems — someone is already being paid to run support.
HELPDESK = {
    "Gorgias": r"gorgias",
    "Zendesk": r"zendesk|zdassets",
    "Re:amaze": r"reamaze",
    "Freshdesk": r"freshdesk|freshworks",
    "Help Scout": r"helpscout|beacon-v2",
    "Richpanel": r"richpanel",
    "HubSpot": r"hs-scripts|hubspot",
    "Kustomer": r"kustomer",
}

# Chat widgets — a front door, usually with no ticketing behind it.
LIVECHAT = {
    "Intercom": r"intercom(?:cdn|settings)",
    "Tidio": r"tidio",
    "Crisp": r"crisp\.chat",
    "Tawk.to": r"tawk\.to",
    "LiveChat": r"livechatinc",
    "Shopify Inbox": r"shopify_chat|shopify-chat|chat\.shopifyapps",
    "Drift": r"drift\.com|driftt",
    "Zalo/Messenger": r"facebook\.com/plugins/customer_chat|fb-customerchat",
    "Klaviyo Chat": r"klaviyo.*chat",
    "Gladly": r"gladly",
}

HOURS_RE = [
    r"mon(?:day)?\s*[-–to]+\s*fri(?:day)?", r"\d{1,2}\s*(?:am|pm)\s*[-–to]+\s*\d{1,2}\s*(?:am|pm)",
    r"within\s+\d+\s*(?:hours|business days)", r"response\s+time", r"we\s+reply\s+within",
    r"24/7", r"business hours",
]

_lock = threading.Lock()


def log(m: str) -> None:
    with _lock:
        print(m, file=sys.stderr, flush=True)


def host_of(raw: str) -> str | None:
    s = raw.strip()
    if not s or s.startswith("#"):
        return None
    if "://" not in s:
        s = "https://" + s
    h = (urlparse(s).hostname or "").lower()
    if not h or "." not in h:
        return None
    return h[4:] if h.startswith("www.") else h


def get(url: str, timeout: int):
    try:
        return requests.get(url, headers={"User-Agent": UA}, timeout=timeout, allow_redirects=True)
    except requests.RequestException:
        return None


def hits(body: str, table: dict) -> str:
    return ", ".join(n for n, pat in table.items() if re.search(pat, body, re.I))


def probe(store: str, timeout: int) -> dict:
    row = {
        "store": store, "verdict": "unreachable", "helpdesk": "", "livechat": "",
        "self_serve": "", "phone": "", "whatsapp": "", "contact_form": "",
        "hours_promised": "", "products": "", "notes": "",
    }

    r = get(f"https://{store}/", timeout)
    if r is None:
        r = get(f"http://{store}/", timeout)
    if r is None or r.status_code >= 400 or not (r.text or ""):
        row["notes"] = f"HTTP {r.status_code}" if r is not None else "DNS/TLS/timeout"
        return row

    body = r.text
    row["helpdesk"] = hits(body, HELPDESK)
    row["livechat"] = hits(body, LIVECHAT)
    row["self_serve"] = "yes" if re.search(r"/faq|help[- ]cent|/support\b|knowledge base", body, re.I) else ""
    row["phone"] = "yes" if re.search(r"tel:\+?[\d\-\(\)\s]{7,}", body, re.I) else ""
    row["whatsapp"] = "yes" if re.search(r"wa\.me/|whatsapp", body, re.I) else ""
    row["contact_form"] = "yes" if re.search(r"<form[^>]*(contact|inquir)", body, re.I) else ""
    row["hours_promised"] = "yes" if any(re.search(p, body, re.I) for p in HOURS_RE) else ""

    # Catalogue size as a rough ticket-volume proxy. Both endpoints are public
    # when present; absence just leaves the field blank.
    for path in ("/products.json?limit=250", "/wp-json/wc/store/products?per_page=100"):
        pr = get(f"https://{store}{path}", timeout)
        if pr is not None and pr.status_code == 200:
            try:
                j = json.loads(pr.text)
                n = len(j.get("products", j) if isinstance(j, dict) else j)
                if n:
                    row["products"] = n
                    break
            except (json.JSONDecodeError, ValueError, AttributeError, TypeError):
                pass

    if row["helpdesk"]:
        row["verdict"] = "COLD"
    elif row["livechat"]:
        row["verdict"] = "WARM"
    else:
        row["verdict"] = "HOT"
    return row


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="support_stack.csv")
    ap.add_argument("--workers", type=int, default=5)
    ap.add_argument("--timeout", type=int, default=25)
    args = ap.parse_args()

    hosts, seen = [], set()
    with open(args.input, encoding="utf-8", errors="replace") as fh:
        for ln in fh:
            h = host_of(ln)
            if h and h not in seen:
                seen.add(h)
                hosts.append(h)

    log(f"→ probing support stack on {len(hosts)} stores…\n")
    rows, done = [], 0
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(probe, h, args.timeout): h for h in hosts}
        for f in as_completed(futs):
            try:
                row = f.result()
            except Exception as e:
                row = {"store": futs[f], "verdict": "error", "helpdesk": "", "livechat": "",
                       "self_serve": "", "phone": "", "whatsapp": "", "contact_form": "",
                       "hours_promised": "", "products": "", "notes": str(e)}
            rows.append(row)
            done += 1
            icon = {"HOT": "🔥", "WARM": "🟡", "COLD": "🧊"}.get(row["verdict"], "💀")
            stack = row["helpdesk"] or row["livechat"] or "nothing"
            log(f"  [{done}/{len(hosts)}] {icon} {row['verdict']:<12}{row['store']:<32}"
                f"{str(row['products'] or '-'):>5} prod   {stack}  {row['notes']}")

    order = {"HOT": 0, "WARM": 1, "COLD": 2}
    rows.sort(key=lambda r: (order.get(r["verdict"], 9), r["store"]))
    fields = ["store", "verdict", "helpdesk", "livechat", "self_serve", "phone",
              "whatsapp", "contact_form", "hours_promised", "products", "notes"]
    with open(args.output, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)

    from collections import Counter
    log(f"\n  {dict(Counter(r['verdict'] for r in rows))} → {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
