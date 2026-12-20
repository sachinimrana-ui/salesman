---
name: salesman
description: Finds B2B sales leads for social-compliance audit and consulting services from public sources only. Given countries and standards (for example SMETA/Sedex, SLCP, amfori BSCI, WRAP, SA8000, ISO 9001/14001/45001), it looks for factories that publicly say they hold or follow those standards, and for brands and buyers that publicly require social code-of-conduct audits from suppliers. It records only contact details the company itself publishes, with the source URL and the date seen, and writes an Excel workbook with one sheet per country plus brand sheets. It can also produce a "new leads only" list against an earlier workbook. Use when someone asks to build, refresh or extend a prospect or lead list of factories, suppliers, exporters, brands or buyers for audit, certification, verification or compliance-consulting services. It never logs in to audit platforms, never buys or scrapes personal data, and never sends outreach itself.
license: MIT
---

# salesman

A lead-finding skill for people who sell social-compliance audit, verification
and consulting services. It turns public information (a factory's own website,
open supply-chain databases, brands' published supplier lists, certification
registers, trade directories) into a clean, sourced spreadsheet that a human
then works through by hand.

The skill is the method. The scripts in `scripts/` only validate, de-duplicate
and write the records you collected. The searching and reading are done with
your normal web-search and web-fetch tools.

Read `references/guardrails.md` before the first search of every run. The
guardrails are part of the skill, not optional extras.

## 1. Agree the scope

Ask only for what is missing. Use sensible defaults and say which you used.

| Input | Default if not given |
|---|---|
| Countries | Ask. Never guess. |
| Standards to look for | SMETA/Sedex, SLCP, amfori BSCI |
| Sectors | Apparel, textiles, footwear, leather, home textiles |
| Brand sheets | Yes, one per country |
| Target size | About 25 factories per country per run |
| Output | `leads/salesman-leads.xlsx` in the working folder |
| Previous workbook for "new only" | None |

Write the agreed scope down at the top of your notes, so the run can be
repeated next week with the same settings.

## 2. Check the rules before you search

1. Read `references/guardrails.md`.
2. Load the blocked-domain list in `config/blocked_domains.txt`. No record may
   use one of those domains as its source.
3. For any site you plan to read more than a page or two of, check robots.txt:
   `python3 scripts/salesman.py robots <url>`. If it says `disallowed`, skip that
   site.

## 3. Search

Use the source catalogue in `references/sources.md`. For each country and
standard, combine these query shapes (adapt the language to the country):

- `"<standard>" <sector> manufacturer <country or city>` (for example
  `"SMETA" garment manufacturer Tiruppur`)
- `"<standard>" "audited" OR "compliant" OR "member" <sector> exporter <country>`
- `<sector> factory <city> "social compliance" certifications`
- `site:<country TLD> "<standard>" factory`
- For brands: `"supplier code of conduct" "<standard>" <sector> brand`,
  `"supplier list" <sector> brand <country>`,
  `"vendor onboarding" "social audit" <sector>`

Run the plain queries and the named-source queries side by side. Search
results are leads to check, not facts.

## 4. Verify each candidate on a page the company controls

A candidate becomes a record only when all of these hold:

1. **The claim is public and current.** The company's own site, its Open Supply
   Hub profile, a brand's published supplier list, or a certification body's
   public register states the standard. Copy a short quote (25 words at most)
   into `claim_evidence` and the page into `claim_source_url`.
2. **The contact is published by the company for business contact.** A contact
   page, footer, directory listing the company filled in, or a brand's supplier
   or sourcing contact page. Copy it as written. Record the page in
   `contact_source_url`.
3. **A named person** is recorded only when the company itself publishes that
   person's name and role for business contact. Never look a person up
   elsewhere, never guess an email pattern, never use personal social profiles.
4. **Dates.** `date_seen` is today. `cert_or_audit_date` only if the company
   publishes it. Never infer a date.
5. **Unsure?** Leave the field empty and say why in `notes`. An empty cell is
   better than a wrong one.

Never treat a certificate claim as proof of a valid certificate. The sheet says
what the company claims, where, and when you saw it.

## 5. Record

Collect records as JSON (a list of objects). Field definitions are in
`references/schema.md`; `examples/sample_leads.json` shows the shape with
made-up data. Minimum fields:

- factories: `kind`, `company`, `country`, `standards`, `claim_evidence`,
  `claim_source_url`, `date_seen`
- brands: `kind`, `company`, `country`, `requirements`, `claim_source_url`,
  `date_seen`

## 6. Build the workbook

```bash
python3 scripts/salesman.py validate leads.json
python3 scripts/salesman.py build leads.json -o leads/salesman-leads.xlsx
```

`validate` stops on errors (missing source, blocked domain, bad date, unknown
standard) and lists warnings (free-mail address, no contact found). Fix errors
before building. `build` de-duplicates, then writes:

- one sheet per country for factories (for example `India`, `Indonesia`)
- one `Brands - <country>` sheet per country that has brand records
- a `Sources` sheet (every URL used, with the date seen)
- a `About this file` sheet (scope, date, guardrails, how to use it)

## 7. New leads only (repeat runs)

```bash
python3 scripts/salesman.py diff leads.json --previous leads/last-week.xlsx -o leads/new-this-week.xlsx
```

Rows match on website domain first, then on company name and country. Only
records that were not in the previous workbook are written.

## 8. Report and hand over

Report in a few lines: counts per sheet, which sources gave the most, what you
could not verify, and anything that looked wrong (for example a claim older
than three years).

If the user wants to reach out, offer the templates in
`references/outreach-templates.md` as drafts for them to edit and send one at a
time from their own mailbox. **Never send email, messages, form submissions or
connection requests yourself, and never build a bulk-mail list.** Sending is
always the user's decision and action.

## What this skill will not do

- Log in to, scrape or automate Sedex, the SLCP Gateway, amfori, or any other
  audit or certification platform, or use anyone else's account there.
- Buy, scrape or enrich contacts from data brokers, people-search sites or
  social networks.
- Collect personal phone numbers or personal emails that the company did not
  publish for business contact.
- Bypass logins, paywalls, CAPTCHAs, rate limits or robots.txt.
- Send outreach, sign anyone up to a mailing list, or submit forms.
- Claim a factory is certified when it only says so on its own site.
