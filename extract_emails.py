#!/usr/bin/env python3
"""
Shopify store contact-email extractor for CartRevive outreach.

Input:  a text file with one store per line (any format — bare domain, www,
        https://, myshopify.com, trailing paths are all tolerated).
Output: a CSV with one row per store: best email + every email found.

Strategy per store, cheapest-first, stops as soon as a usable email is found:
  1. Direct HTTPS fetch of the page (fast, no third-party rate limit)
  2. Jina Reader fallback (https://r.jina.ai/<url>) when the store blocks us

Shopify's /policies/* pages are tried first: Shopify requires merchants to put
real contact info there, so they hit far more often than /pages/contact — which
is usually just a form with no address on it.

Usage:
    python3 extract_emails.py stores.txt -o leads.csv
    python3 extract_emails.py stores.txt -o leads.csv --workers 4 --delay 1.0

Needs `requests`. Run it with the Agent Reach venv:
    ../AgentReach/.venv/bin/python extract_emails.py stores.txt -o leads.csv
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

import requests

# Ordered by hit rate. Shopify's policy pages carry legally-required contact
# info; /pages/contact is often a bare form. The bare /contact style paths cover
# Wix, Squarespace, WooCommerce and Weebly stores, which don't use /pages/*.
CANDIDATE_PATHS = [
    "/policies/contact-information",
    "/pages/contact",
    "/pages/contact-us",
    "/contact",
    "/contact-us",
    "/policies/refund-policy",
    "/policies/privacy-policy",
    "",  # homepage — footer often carries the address
    "/support",
    "/pages/support",
    "/help",
    "/about",
    "/about-us",
    "/pages/about",
    "/pages/about-us",
    "/faq",
    "/pages/faq",
    "/privacy-policy",
    "/terms-and-conditions",
]

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")

# Asset filenames and retina sprites regularly look like email addresses.
ASSET_SUFFIXES = (
    ".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".ico",
    ".css", ".js", ".woff", ".woff2", ".ttf", ".eot", ".mp4", ".pdf",
)

# Platform/vendor addresses that are not the merchant.
THIRD_PARTY_DOMAINS = {
    "shopify.com", "myshopify.com", "shopifyplus.com", "klaviyo.com",
    "gorgias.com", "judge.me", "yotpo.com", "recharge.com", "loox.io",
    "sentry.io", "wixpress.com", "squarespace.com", "bigcommerce.com",
    "woocommerce.com", "mailchimp.com", "omnisend.com", "attentive.com",
    "postscript.io", "smsbump.com", "stripe.com", "paypal.com",
    "google.com", "gstatic.com", "facebook.com", "instagram.com",
    "w3.org", "schema.org", "example.com", "domain.com", "email.com",
    "yourstore.com", "sentry-next.wixpress.com", "cloudflare.com",
}

# Placeholder locals that are never a real inbox worth mailing.
JUNK_LOCALS = {
    "noreply", "no-reply", "donotreply", "do-not-reply", "postmaster",
    "abuse", "example", "you", "youremail", "your-email", "name",
    "email", "test", "user", "someone", "sentry",
}

FREE_MAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "yahoo.co.uk", "hotmail.com",
    "outlook.com", "live.com", "icloud.com", "me.com", "aol.com",
    "protonmail.com", "proton.me", "gmx.com", "zoho.com", "mail.com",
}

ROLE_LOCALS = {
    "info", "support", "hello", "hi", "hey", "contact", "sales", "help",
    "care", "customerservice", "customer-service", "service", "orders",
    "shop", "team", "admin", "enquiries", "inquiries", "ask", "wholesale",
}

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

_print_lock = threading.Lock()


def log(msg: str) -> None:
    with _print_lock:
        print(msg, file=sys.stderr, flush=True)


def normalize_store(raw: str) -> str | None:
    """Reduce any pasted form of a store reference to a bare hostname."""
    s = raw.strip().strip(",").strip()
    if not s or s.startswith("#"):
        return None
    if "@" in s and "://" not in s:  # someone pasted an email by mistake
        return None
    if "://" not in s:
        s = "https://" + s
    host = (urlparse(s).hostname or "").lower()
    if not host or "." not in host:
        return None
    return host[4:] if host.startswith("www.") else host


def registrable(domain: str) -> str:
    """Good-enough eTLD+1 for scoring. Handles the common .co.uk style."""
    parts = domain.lower().split(".")
    if len(parts) >= 3 and parts[-2] in {"co", "com", "org", "net", "gov", "ac"}:
        return ".".join(parts[-3:])
    return ".".join(parts[-2:]) if len(parts) >= 2 else domain


def clean(email: str) -> str:
    """Strip artefacts that ride along when an address is scraped out of a href.

    `mailto:%20orders@x.com` and `&nbsp;info@x.com` both survive the address
    regex, so trim URL-encoded bytes and stray punctuation off both ends.
    """
    e = email.strip().lower().rstrip(".,;:)>\"'")
    local, at, domain = e.rpartition("@")
    if not at:
        return ""
    local = re.sub(r"^(?:%[0-9a-f]{2}|&nbsp;|[^a-z0-9])+", "", local)
    return f"{local}@{domain}" if local else ""


def is_plausible(email: str) -> bool:
    email = email.lower()
    local, _, domain = email.rpartition("@")
    if not local or not domain:
        return False
    if email.endswith(ASSET_SUFFIXES):
        return False
    if re.search(r"@\d+x\b", email) or local.endswith(("@2x", "@3x")):
        return False
    if local in JUNK_LOCALS or any(local.startswith(j) for j in ("noreply", "no-reply", "donotreply")):
        return False
    if registrable(domain) in THIRD_PARTY_DOMAINS or domain in THIRD_PARTY_DOMAINS:
        return False
    if len(email) > 100 or ".." in email:
        return False
    # Hashed/tracking pseudo-addresses.
    if len(local) > 30 and not any(c in local for c in "._-"):
        return False
    return True


def classify(email: str, store: str) -> tuple[str, int]:
    """Return (label, score). Higher score = better outreach target."""
    local, _, domain = email.lower().rpartition("@")
    store_reg = registrable(store)
    dom_reg = registrable(domain)

    if dom_reg == store_reg:
        label = "role@own-domain" if local in ROLE_LOCALS else "named@own-domain"
        return label, (90 if local in ROLE_LOCALS else 100)
    if dom_reg in FREE_MAIL_DOMAINS:
        return "free-mail", 70
    return "other-domain", 30


def fetch(url: str, timeout: int) -> str | None:
    """Direct fetch, then Jina Reader as fallback."""
    try:
        r = requests.get(
            url,
            headers={"User-Agent": UA, "Accept": "text/html,*/*"},
            timeout=timeout,
            allow_redirects=True,
        )
        if r.status_code == 200 and r.text:
            return r.text
        # 404 means the path genuinely isn't there — don't burn a Jina call.
        if r.status_code == 404:
            return None
    except requests.RequestException:
        pass

    for attempt in range(2):
        try:
            r = requests.get(
                "https://r.jina.ai/" + url,
                headers={"User-Agent": UA},
                timeout=timeout + 20,
            )
            if r.status_code == 200 and r.text:
                return r.text
            if r.status_code in (429, 503):
                time.sleep(3 * (attempt + 1))
                continue
            return None
        except requests.RequestException:
            time.sleep(2)
    return None


def harvest(store: str, timeout: int, delay: float) -> dict:
    """Walk the candidate paths for one store, stop at the first good email."""
    found: dict[str, str] = {}  # email -> source url
    best: tuple[int, str, str] | None = None

    for path in CANDIDATE_PATHS:
        url = f"https://{store}{path}"
        body = fetch(url, timeout)
        if delay:
            time.sleep(delay)
        if not body:
            continue

        for m in EMAIL_RE.findall(body):
            email = clean(m)
            if not email or not is_plausible(email) or email in found:
                continue
            found[email] = url
            _, score = classify(email, store)
            if best is None or score > best[0]:
                best = (score, email, url)

        # An address on the store's own domain is as good as it gets — stop.
        if best and best[0] >= 90:
            break

    if best:
        label, _ = classify(best[1], store)
        return {
            "store": store,
            "email": best[1],
            "email_type": label,
            "source_url": best[2],
            "all_emails": " | ".join(sorted(found)),
            "status": "ok",
        }
    return {
        "store": store,
        "email": "",
        "email_type": "",
        "source_url": "",
        "all_emails": "",
        "status": "no_email_found",
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", help="text file, one store per line")
    ap.add_argument("-o", "--output", default="leads.csv", help="output CSV (default: leads.csv)")
    ap.add_argument("--workers", type=int, default=5, help="parallel stores (default: 5)")
    ap.add_argument("--delay", type=float, default=0.7, help="seconds between requests per worker")
    ap.add_argument("--timeout", type=int, default=25, help="per-request timeout seconds")
    args = ap.parse_args()

    with open(args.input, encoding="utf-8", errors="replace") as fh:
        raw_lines = [ln for ln in fh.read().replace(",", "\n").splitlines()]

    stores, seen = [], set()
    for ln in raw_lines:
        host = normalize_store(ln)
        if host and host not in seen:
            seen.add(host)
            stores.append(host)

    if not stores:
        log("No valid store domains found in input.")
        return 1

    log(f"→ {len(stores)} unique stores. Extracting with {args.workers} workers…\n")

    rows: list[dict] = []
    done = 0
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(harvest, s, args.timeout, args.delay): s for s in stores}
        for fut in as_completed(futures):
            store = futures[fut]
            try:
                row = fut.result()
            except Exception as exc:  # keep the run alive; record the failure
                row = {
                    "store": store, "email": "", "email_type": "",
                    "source_url": "", "all_emails": "", "status": f"error: {exc}",
                }
            rows.append(row)
            done += 1
            mark = "✓" if row["email"] else "·"
            log(f"  [{done}/{len(stores)}] {mark} {store:<38} {row['email'] or row['status']}")

    rows.sort(key=lambda r: (r["email"] == "", r["store"]))
    fields = ["store", "email", "email_type", "source_url", "all_emails", "status"]
    with open(args.output, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)

    hits = sum(1 for r in rows if r["email"])
    own = sum(1 for r in rows if r["email_type"].endswith("own-domain"))
    log(
        f"\n{'='*54}\n"
        f"  {hits}/{len(rows)} stores with an email  ({hits/len(rows)*100:.0f}% hit rate)\n"
        f"  {own} on the store's own domain (best quality)\n"
        f"  written to {args.output}\n{'='*54}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
