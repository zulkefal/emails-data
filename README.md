# Shopify Lead Finder

Turns an Apollo export into a verified outreach list.

Apollo gives you companies and websites but **withholds the email addresses** — it sells
you the *status* ("verified", "unavailable") and leaves the `Email` column blank. This
pipeline takes those websites, works out what each store actually runs, scrapes the contact
address the store publishes itself, checks the domain can receive mail, and writes campaign-
ready spreadsheets.

Scraped addresses beat guessed ones. Most tools guess `firstname@domain.com` and bounce;
these come off the store's own contact and policy pages, so they are addresses that exist.

---

## ⚠️ Never commit lead data

`.gitignore` blocks Apollo exports and every generated file. Do not override it.

Apollo exports are **licensed data containing named individuals** — full name, job title,
LinkedIn URL. Scraped contact emails are personal data too. Publishing either to a public
repo breaks Apollo's terms and exposes you under GDPR/CCPA. **The code is the shareable
part. The data never is.**

---

## Install

Needs **Python 3.10+** (3.11 recommended).

```bash
git clone <your-repo-url> shopify-lead-finder
cd shopify-lead-finder

python3.11 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

Check your Python first — macOS ships 3.9, which is too old:

```bash
python3 --version        # if < 3.10, use python3.11 explicitly
```

---

## Folder layout

```
data/        ← drop new Apollo exports here
usedData/    ← processed exports move here automatically (still read!)
leads/       ← generated spreadsheets land here
```

**`usedData/` is read on every run, not just stored.** The build scripts pull contact name,
job title, employee count, country and LinkedIn URL out of the exports at build time — not
only while probing. Delete a processed export and the next rebuild silently blanks those
columns. Archive them; never bin them.

---

## Quick start

**1. Drop your Apollo exports into `data/`**

```bash
cp ~/Downloads/Details_*.xlsx data/
```

Any `.xlsx` works — the filename does not matter. Add as many as you like; they are merged
and de-duplicated by store domain.

Your export needs Apollo's default columns: `Company Website`, `Company Name`, `Full Name`,
`First Name`, `Job Title`, `Employees`, `Country`, `Company Country`, `Company City`,
`Keywords`, `Linkedin Url`, `Company Phone Numbers`.

**2. Run the pipeline**

```bash
python pipeline.py
```

Probes every unique domain across four stages, caches each one, then **moves the processed
exports from `data/` to `usedData/`**. Expect **~20-40 minutes per 200 new stores** — it is
polite to the sites it reads.

Re-running is cheap: only domains it has never seen get probed, so adding an eighth export
costs one export's worth of requests.

**3. Verify deliverability**

```bash
python verify_mx.py cache_emails.csv -o verified_emails.csv --workers 4
```

**4. Build the spreadsheets**

```bash
python build_two_sheets.py
```

Writes `leads/CartRevive_Leads.xlsx` (the Shopify-app offer) and `leads/Support_Leads.xlsx`
(the customer-support offer). Optional Shopify-only slice in a flat outreach format:

```bash
python build_support_shopify_csv.py --xlsx
python build_support_shopify_csv.py --skip-probe   # rebuild instantly, no network
```

**Next batch?** Drop the new export in `data/`, run the same four commands. Everything already
probed is served from cache.

Override any folder with an env var: `DATA_DIR`, `USED_DIR`, `LEADS_DIR`.

---

## What each script does

| Script | Job |
|---|---|
| `pipeline.py` | Orchestrates everything. Caches four stages; probes only new domains. |
| `detect_shopify.py` | Platform gate. `/cart.js` returning cart JSON is definitive; falls back to the `X-ShopId` header and Shopify CDN assets. Also names Woo/Wix/Squarespace/BigCommerce. |
| `extract_emails.py` | Scrapes the published contact address. Tries `/policies/contact-information` first — Shopify requires real contact info there, so it beats `/pages/contact`, usually a bare form — then generic `/contact`, `/about`, `/support` for non-Shopify platforms. |
| `detect_support_stack.py` | Scores support pain. **HOT** = no helpdesk and no chat widget. **WARM** = chat widget only. **COLD** = real helpdesk installed. Detects Gorgias, Zendesk, Intercom, Crisp, Tidio, Tawk.to, HubSpot, Shopify Inbox. |
| `enrich_stores.py` | DTC verdict from `/products.json` — a quote-gated B2B store has no abandoned carts. |
| `verify_mx.py` | DNS deliverability: MX, SPF, DMARC, mail provider, catch-all risk. |
| `build_two_sheets.py` | Two campaign workbooks + a Do Not Mail sheet + a Criteria sheet. |
| `build_support_shopify_csv.py` | Shopify-only slice with `Sub-niche` and a plain-English `Pain Signal` per store. |

Every script runs standalone against a text file of domains, one per line
(see `examples/domains.example.txt`):

```bash
python detect_shopify.py domains.txt -o platforms.csv
python extract_emails.py domains.txt -o leads.csv
```

---

## Output

`Support_Leads.xlsx` and `CartRevive_Leads.xlsx` carry a priority score, the contact,
platform, support stack, and an `also_in_other_list` flag. `Support_Leads_Shopify.csv` is
the flat version:

| Column | Example |
|---|---|
| `Email` | `customerservice@livelyghosts.com` |
| `Store Name` | Lively Ghosts |
| `Store URL` | livelyghosts.com |
| `Sub-niche` | Footwear, Jewelry & accessories |
| `Pain Signal` | No helpdesk, no chat widget; team of 1 — owner is answering tickets |
| `Country` | United States |
| `Owner First Name` | Lindsay |

`Pain Signal` is written to be pasted straight into an email.

---

## Gotchas worth knowing

Each of these silently produced a **wrong list** before it was fixed. If you fork the code,
keep the fixes.

1. **Apollo's `Email` column is usually 0% filled.** Check the fill rate before trusting any
   export — it sells status, not addresses.
2. **A DNS timeout is not a missing MX record.** Hammering one public resolver gets you
   throttled, and treating that silence as "no mail server" marked 164 of 331 live addresses
   as guaranteed bounces. `verify_mx.py` rotates resolvers, retries, and reports `DNS_ERROR`
   separately from `NO_MX`. Never conflate unknown with failure.
3. **Jurisdiction follows `Company Country`, not `Country`.** Apollo lists offshore staff
   against US companies; scoring the person's country disqualifies real US businesses.
4. **Shopify 403s a spoofed browser User-Agent** on `/products.json`. A Chrome UA gets 403;
   an honest tool identifier gets 200 on the same store. Do not spoof browsers here.
5. **Shopify rate-limits `/products.json` per IP.** At volume most stores return 429 no matter
   how patient you are. The limit resets — re-run later rather than recording an empty catalogue.
6. **The scraped email does not belong to the Apollo person on the same row.** Different
   sources. Personalize by company name, not first name, unless you verified it yourself.
7. **Company names mislead about the business model.** Probing `/products.json` reversed two
   judgements here: one "Safety Apparel" firm was genuinely DTC, one consumer-sounding brand
   was wholesale-only with no public catalogue.
8. **Contact pages glue phone numbers into addresses** (`750-9910office@…`). Roughly 1.5% get
   flagged `REVIEW` in `Notes/Flags` rather than auto-corrected — guessing an address is worse
   than eyeballing five rows.

---

## Before you send

- **DNS checks the domain, not the mailbox.** Run the final list through a paid verifier
  (MillionVerifier is ~$0.0005/email) before the first send.
- **Use a separate sending domain**, warmed for 2-3 weeks. Never cold-email from the domain
  that sends your product's transactional mail — complaints degrade the reputation your app
  depends on, and most transactional providers prohibit cold outreach outright.
- **Jurisdiction.** US CAN-SPAM allows B2B cold email with accurate headers, a physical
  address and a working opt-out. Canada's CASL is consent-first and the EU needs a
  legitimate-interest basis; `build_two_sheets.py` already holds those back.
- **Honour unsubscribes immediately**, including replies that just say "stop".

---

## License

MIT. No warranty — you are responsible for how you use the addresses it produces.
