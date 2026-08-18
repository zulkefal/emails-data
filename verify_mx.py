#!/usr/bin/env python3
"""
DNS-level deliverability check for a scraped lead list. Free, no API key.

What this DOES prove
    the domain has working mail infrastructure, so a send has somewhere to land.
    Catches parked domains, expired domains, typo'd domains and stores whose site
    is alive but whose mail was never configured — the loudest bounce sources.

What this does NOT prove
    that the individual mailbox exists. `info@realstore.com` can still bounce on a
    domain with perfect MX. Only an SMTP probe or a paid verifier answers that, and
    a catch-all domain cannot be answered at all.

Per email it records:
    mx_found       domain publishes MX (or an implicit-MX A record per RFC 5321)
    mx_provider    Google / Microsoft 365 / Zoho / ImprovMX / Shopify / self-hosted…
    spf / dmarc    sender policies present — a proxy for a maintained mail setup
    catch_all_risk forwarding services and catch-all setups accept anything, so a
                   "valid" verdict from any verifier is unreliable for them
    verdict        SAFE | RISKY | DNS_ERROR | NO_MX | BAD_SYNTAX

DNS_ERROR is deliberately separate from NO_MX. A resolver that times out has told
you nothing; treating that silence as "no mail server" throws away live addresses.

Usage:
    python3 verify_mx.py cache_emails.csv -o verified_emails.csv
    python3 verify_mx.py CartRevive_Master_Leads.xlsx -o verified_emails.csv
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import dns.exception
import dns.resolver

SYNTAX = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

# MX hostname fingerprints → who actually runs the mailbox.
PROVIDERS = [
    ("Google Workspace", r"google\.com|googlemail\.com|aspmx"),
    ("Microsoft 365", r"outlook\.com|protection\.outlook|office365"),
    ("Zoho", r"zoho"),
    ("ImprovMX", r"improvmx"),
    ("ForwardEmail", r"forwardemail"),
    ("Proton", r"protonmail|proton\.me"),
    ("Fastmail", r"messagingengine|fastmail"),
    ("Yahoo", r"yahoodns|yahoo\.com"),
    ("GoDaddy", r"secureserver\.net|godaddy"),
    ("Namecheap PrivateEmail", r"privateemail"),
    ("Rackspace", r"emailsrvr"),
    ("Mimecast", r"mimecast"),
    ("Proofpoint", r"pphosted|proofpoint"),
    ("Barracuda", r"barracuda"),
    ("Hostinger", r"hostinger"),
    ("Bluehost/HostGator", r"bluehost|hostgator|websitewelcome"),
    ("IONOS", r"ionos|1and1"),
    ("Shopify Email", r"shopify"),
    ("Cloudflare", r"cloudflare"),
    ("Titan", r"titan\.email|flockmail"),
    ("Mailgun", r"mailgun"),
    ("Zone/Other ESP", r"sendgrid|mailchimp"),
]

# These accept mail for any local part, so a mailbox-level "valid" means nothing.
CATCH_ALL_PRONE = {"ImprovMX", "ForwardEmail", "Cloudflare"}

ROLE_LOCALS = {
    "info", "support", "hello", "hi", "hey", "contact", "sales", "help", "care",
    "customerservice", "service", "orders", "shop", "team", "admin", "office",
    "enquiries", "inquiries", "ask", "wholesale", "onlinestore", "store",
}

_lock = threading.Lock()
_dns_cache: dict[str, dict] = {}

# One resolver per upstream, tried in turn. Hammering a single public resolver
# gets the whole run throttled, and a throttled query is indistinguishable from
# a timeout — which must never be reported as "no MX".
NAMESERVERS = [["1.1.1.1", "1.0.0.1"], ["8.8.8.8", "8.8.4.4"], ["9.9.9.9", "149.112.112.112"]]


def _resolvers():
    out = []
    for ns in NAMESERVERS:
        r = dns.resolver.Resolver(configure=False)
        r.nameservers = ns
        r.timeout = 6.0
        r.lifetime = 12.0
        out.append(r)
    return out


RESOLVERS = _resolvers()


def query(name: str, rdtype: str):
    """Query with resolver rotation. Raises Timeout only if every upstream fails.

    Distinguishing "the resolver did not answer" from "the domain has no MX" is
    the whole point: the first is unknown and retryable, the second is a bounce.
    """
    last: Exception | None = None
    for attempt in range(len(RESOLVERS) * 2):
        r = RESOLVERS[attempt % len(RESOLVERS)]
        try:
            return r.resolve(name, rdtype)
        except (dns.resolver.NXDOMAIN, dns.resolver.NoAnswer):
            raise  # authoritative — do not retry
        except (dns.exception.Timeout, dns.resolver.NoNameservers, dns.resolver.LifetimeTimeout) as e:
            last = e
            time.sleep(0.4 * (attempt + 1))
    raise dns.exception.Timeout(timeout=0) if last is None else last


def log(m: str) -> None:
    with _lock:
        print(m, file=sys.stderr, flush=True)


def txt_records(domain: str) -> list[str]:
    try:
        return [b"".join(r.strings).decode("utf-8", "replace") for r in query(domain, "TXT")]
    except dns.exception.DNSException:
        return []


def lookup_domain(domain: str) -> dict:
    """Resolve the mail posture of one domain. Cached — lists repeat domains."""
    with _lock:
        if domain in _dns_cache:
            return _dns_cache[domain]

    info = {"mx_found": "no", "mx_hosts": "", "mx_provider": "", "spf": "no",
            "dmarc": "no", "catch_all_risk": "", "dns_note": ""}
    try:
        answers = sorted(query(domain, "MX"), key=lambda r: r.preference)
        hosts = [str(r.exchange).rstrip(".").lower() for r in answers]
        # A single "." exchange is an explicit null MX: the domain refuses mail.
        if hosts and hosts != [""] and hosts[0] != "":
            info["mx_found"] = "yes"
            info["mx_hosts"] = ", ".join(hosts[:3])
            joined = " ".join(hosts)
            info["mx_provider"] = next(
                (name for name, pat in PROVIDERS if re.search(pat, joined, re.I)), "self-hosted/other"
            )
        else:
            info["dns_note"] = "null MX — domain refuses mail"
    except dns.resolver.NXDOMAIN:
        info["dns_note"] = "NXDOMAIN — domain does not exist"
    except dns.resolver.NoAnswer:
        # RFC 5321 implicit MX: an A record still accepts mail.
        try:
            query(domain, "A")
            info["mx_found"] = "implicit"
            info["mx_provider"] = "implicit A record"
            info["dns_note"] = "no MX, A record fallback — often misconfigured"
        except dns.resolver.NoAnswer:
            info["dns_note"] = "no MX and no A record"
        except dns.exception.DNSException:
            info["mx_found"] = "unknown"
            info["dns_note"] = "DNS unresolved after retries — recheck, do not treat as bounce"
    except (dns.exception.Timeout, dns.resolver.NoNameservers, dns.resolver.LifetimeTimeout):
        # Unknown, NOT a bounce. Conflating these two discards live addresses.
        info["mx_found"] = "unknown"
        info["dns_note"] = "DNS unresolved after retries — recheck, do not treat as bounce"
    except dns.exception.DNSException as e:
        info["mx_found"] = "unknown"
        info["dns_note"] = f"DNS error: {type(e).__name__} — recheck"

    if info["mx_found"] != "no":
        if any(t.lower().startswith("v=spf1") for t in txt_records(domain)):
            info["spf"] = "yes"
        if any("v=dmarc1" in t.lower() for t in txt_records(f"_dmarc.{domain}")):
            info["dmarc"] = "yes"
        if info["mx_provider"] in CATCH_ALL_PRONE:
            info["catch_all_risk"] = f"high — {info['mx_provider']} forwards any address"

    with _lock:
        _dns_cache[domain] = info
    return info


def check(email: str, extra: dict) -> dict:
    row = {"email": email, **{k: extra.get(k, "") for k in ("store", "company", "contact_name")}}
    if not SYNTAX.match(email or ""):
        return {**row, "verdict": "BAD_SYNTAX", "mx_found": "no", "mx_hosts": "",
                "mx_provider": "", "spf": "no", "dmarc": "no", "catch_all_risk": "",
                "is_role": "", "dns_note": "fails address syntax"}

    local, _, domain = email.rpartition("@")
    info = lookup_domain(domain)
    is_role = "yes" if local.lower() in ROLE_LOCALS else ""

    if info["mx_found"] == "unknown":
        verdict = "DNS_ERROR"          # retryable — never treat as a bounce
    elif info["mx_found"] == "no":
        verdict = "NO_MX"              # authoritative — will bounce
    elif info["catch_all_risk"] or info["mx_found"] == "implicit":
        verdict = "RISKY"
    else:
        verdict = "SAFE"

    return {**row, "verdict": verdict, "is_role": is_role, **info}


def load_rows(path: Path) -> list[dict]:
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        out, seen = [], set()
        for ws in wb.worksheets:
            if ws.title in ("Rejected", "All Sites"):
                continue
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            hdr = [str(h or "").strip().lower().replace(" ", "_") for h in rows[0]]
            if "email" not in hdr:
                continue
            for r in rows[1:]:
                d = dict(zip(hdr, [("" if v is None else str(v).strip()) for v in r]))
                e = d.get("email", "")
                if e and e not in seen:
                    seen.add(e)
                    out.append(d)
        return out

    out, seen = [], set()
    for d in csv.DictReader(path.open()):
        e = (d.get("email") or "").strip()
        if e and e not in seen:
            seen.add(e)
            out.append(d)
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input", help="CSV or XLSX containing an `email` column")
    ap.add_argument("-o", "--output", default="verified_emails.csv")
    ap.add_argument("--workers", type=int, default=4)
    args = ap.parse_args()

    rows = load_rows(Path(args.input))
    if not rows:
        log("No emails found in input.")
        return 1
    log(f"→ checking DNS for {len(rows)} addresses…\n")

    out, done = [], 0
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(check, r["email"], r): r["email"] for r in rows}
        for f in as_completed(futs):
            try:
                res = f.result()
            except Exception as e:
                res = {"email": futs[f], "verdict": "error", "dns_note": str(e)}
            out.append(res)
            done += 1
            if done % 25 == 0 or done == len(rows):
                log(f"    {done}/{len(rows)}")

    order = {"SAFE": 0, "RISKY": 1, "DNS_ERROR": 2, "NO_MX": 3, "BAD_SYNTAX": 4}
    out.sort(key=lambda r: (order.get(r["verdict"], 9), r.get("store", ""), r["email"]))
    fields = ["email", "verdict", "store", "company", "contact_name", "is_role", "mx_found",
              "mx_provider", "spf", "dmarc", "catch_all_risk", "mx_hosts", "dns_note"]
    with open(args.output, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(out)

    from collections import Counter
    verdicts = Counter(r["verdict"] for r in out)
    provs = Counter(r.get("mx_provider") for r in out if r.get("mx_provider"))
    log(f"\n{'='*62}")
    for v in ("SAFE", "RISKY", "DNS_ERROR", "NO_MX", "BAD_SYNTAX", "error"):
        if verdicts.get(v):
            log(f"  {verdicts[v]:>4}  {v}")
    log(f"{'='*62}")
    log("\n  Mail providers:")
    for p, n in provs.most_common(12):
        log(f"    {n:>4}  {p}")
    bad = [r for r in out if r["verdict"] in ("NO_MX", "BAD_SYNTAX")]
    if bad:
        log(f"\n  Remove these {len(bad)} before sending — they will bounce:")
        for r in bad[:25]:
            log(f"    {r['email']:<44}{r.get('dns_note','')}")
    log(f"\n  → {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
