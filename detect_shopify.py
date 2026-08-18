#!/usr/bin/env python3
"""
Platform detector — tells you which of a list of sites actually run Shopify.

CartRevive only installs on Shopify, so this is the gate every lead list has to
pass before anyone spends time on emails or copy.

Signals, strongest first:
  1. /cart.js returns Shopify's cart JSON  (definitive — only Shopify serves this)
  2. X-ShopId / X-Shopify-* response headers
  3. cdn.shopify.com assets or a window.Shopify object in the homepage HTML
Also names the platform when it isn't Shopify (Woo, Wix, Squarespace, BigCommerce…)
so you can see what the list is really made of.

Usage:
    python3 detect_shopify.py sites.txt -o platforms.csv
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

import requests

UA = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

OTHER_PLATFORMS = [
    ("WooCommerce", (r"woocommerce", r"wp-content/plugins/woocommerce")),
    ("Wix", (r"static\.wixstatic\.com", r"wix-warmup-data", r"_wixCssStates")),
    ("Squarespace", (r"squarespace\.com", r"static1\.squarespace")),
    ("BigCommerce", (r"bigcommerce\.com", r"cdn\d+\.bigcommerce")),
    ("Magento", (r"/static/version\d+/frontend/", r"Magento_")),
    ("WordPress", (r"wp-content/", r"wp-includes/")),
    ("Webflow", (r"assets\.website-files\.com", r"webflow\.js")),
    ("Etsy", (r"etsy\.com",)),
    ("Weebly", (r"weebly\.com",)),
    ("PrestaShop", (r"prestashop",)),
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
    for scheme_url in (url,):
        try:
            return requests.get(
                scheme_url,
                headers={"User-Agent": UA, "Accept": "*/*"},
                timeout=timeout,
                allow_redirects=True,
            )
        except requests.RequestException:
            return None
    return None


def probe(host: str, timeout: int) -> dict:
    result = {
        "site": host, "platform": "unknown", "is_shopify": "no",
        "signal": "", "final_url": "", "http_status": "", "notes": "",
    }

    # 1. /cart.js — only Shopify answers this with cart JSON.
    r = get(f"https://{host}/cart.js", timeout)
    if r is not None and r.status_code == 200:
        try:
            j = json.loads(r.text)
            if isinstance(j, dict) and "item_count" in j and "items" in j:
                result.update(
                    platform="Shopify", is_shopify="yes",
                    signal="/cart.js cart JSON", final_url=r.url,
                    http_status=str(r.status_code),
                )
                return result
        except (json.JSONDecodeError, ValueError):
            pass

    # 2 + 3. Homepage headers and HTML.
    r = get(f"https://{host}/", timeout)
    if r is None:
        r = get(f"http://{host}/", timeout)
    if r is None:
        result["notes"] = "unreachable (DNS/TLS/timeout)"
        return result

    result["final_url"] = r.url
    result["http_status"] = str(r.status_code)
    headers = {k.lower(): v for k, v in r.headers.items()}
    body = r.text or ""

    if "x-shopid" in headers or "x-shopify-stage" in headers or "x-shardid" in headers:
        result.update(platform="Shopify", is_shopify="yes", signal="X-ShopId header")
        return result

    if re.search(r"cdn\.shopify(cloud)?\.com|myshopify\.com|window\.Shopify|Shopify\.theme", body, re.I):
        result.update(platform="Shopify", is_shopify="yes", signal="Shopify assets in HTML")
        return result

    for name, pats in OTHER_PLATFORMS:
        for p in pats:
            if re.search(p, body, re.I):
                result.update(platform=name, signal=f"matched /{p}/")
                return result

    if r.status_code >= 400:
        result["notes"] = f"HTTP {r.status_code}"
    elif len(body) < 500:
        result["notes"] = "near-empty page (parked?)"
    return result


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="platforms.csv")
    ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--timeout", type=int, default=20)
    args = ap.parse_args()

    with open(args.input, encoding="utf-8", errors="replace") as fh:
        hosts, seen = [], set()
        for ln in fh:
            h = host_of(ln)
            if h and h not in seen:
                seen.add(h)
                hosts.append(h)

    log(f"→ probing {len(hosts)} sites…\n")
    rows, done = [], 0
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(probe, h, args.timeout): h for h in hosts}
        for f in as_completed(futs):
            try:
                row = f.result()
            except Exception as e:
                row = {"site": futs[f], "platform": "error", "is_shopify": "no",
                       "signal": "", "final_url": "", "http_status": "", "notes": str(e)}
            rows.append(row)
            done += 1
            mark = "🟢" if row["is_shopify"] == "yes" else "🔴"
            log(f"  [{done}/{len(hosts)}] {mark} {row['site']:<34} {row['platform']:<14}{row['notes']}")
            time.sleep(0.15)

    rows.sort(key=lambda r: (r["is_shopify"] != "yes", r["site"]))
    with open(args.output, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["site", "platform", "is_shopify", "signal", "final_url", "http_status", "notes"])
        w.writeheader()
        w.writerows(rows)

    shopify = [r for r in rows if r["is_shopify"] == "yes"]
    log(f"\n{'='*56}\n  SHOPIFY: {len(shopify)}/{len(rows)} sites\n{'='*56}")
    for r in shopify:
        log(f"    🟢 {r['site']}")
    from collections import Counter
    log("\n  Other platforms: " + str(dict(Counter(r["platform"] for r in rows if r["is_shopify"] != "yes"))))
    log(f"  written to {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
