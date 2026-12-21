#!/usr/bin/env python3
"""salesman: validate, de-duplicate and write public-source lead records.

Subcommands:
  validate <records.json> [--before-review]   check records against the rules
  dedupe   <records.json> -o <out.json>       merge duplicates (run before the head review)
  build    <records.json> -o <out.xlsx>       write the lead workbook
  diff     <records.json> --previous <old.xlsx> -o <new.xlsx>
                                              write only records not in <old.xlsx>
  check-contacts <records.json> [-o out.json] [--sleep S]
                                              open each cited contact page once and
                                              record whether every phone and email is on it
  robots   <url> [--user-agent UA]            check robots.txt for a URL

The searching itself is done by the agent with its web tools. This script only
fetches robots.txt and, with check-contacts, the contact pages already cited in
the records. It never sends anything anywhere.
"""
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import ipaddress
import json
import re
import socket
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import urllib.robotparser
from html.parser import HTMLParser
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
BLOCKED_DOMAINS_FILE = ROOT / "config" / "blocked_domains.txt"
RENEWAL_FILE = ROOT / "config" / "renewal_cycles.json"
SELLER_PROFILE_FILE = ROOT / "config" / "seller-profile.json"
SELLER_PROFILE_LOCAL = ROOT / "config" / "seller-profile.local.json"

# Canonical standard names, with common spellings mapped to them.
ALLOWED_STANDARDS = {
    # Sedex membership is not an audit. SMETA scope matters for quoting.
    "sedex": "Sedex member",
    "sedex member": "Sedex member",
    "sedex membership": "Sedex member",
    "smeta": "SMETA (scope unknown)",
    "sedex smeta": "SMETA (scope unknown)",
    "smeta (scope unknown)": "SMETA (scope unknown)",
    "smeta 2-pillar": "SMETA 2-pillar",
    "smeta 2 pillar": "SMETA 2-pillar",
    "2-pillar smeta": "SMETA 2-pillar",
    "smeta 4-pillar": "SMETA 4-pillar",
    "smeta 4 pillar": "SMETA 4-pillar",
    "4-pillar smeta": "SMETA 4-pillar",
    "slcp": "SLCP",
    "amfori bsci": "amfori BSCI",
    "bsci": "amfori BSCI",
    "amfori": "amfori BSCI",
    "wrap": "WRAP",
    "sa8000": "SA8000",
    "sa 8000": "SA8000",
    "iso 9001": "ISO 9001",
    "iso 14001": "ISO 14001",
    "iso 45001": "ISO 45001",
    "iso 50001": "ISO 50001",
    "gots": "GOTS",
    "oeko-tex": "OEKO-TEX",
    "higg fslm": "Higg FSLM",
    "fslm": "Higg FSLM",
    "c-tpat": "C-TPAT",
    "ctpat": "C-TPAT",
    "grs": "GRS",
    "fsc": "FSC",
    "brand coc": "Brand CoC",
    "own coc": "Brand CoC",
}

FREE_MAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "yahoo.co.in", "yahoo.co.id",
    "outlook.com", "hotmail.com", "live.com", "rediffmail.com", "icloud.com",
    "aol.com", "proton.me", "protonmail.com", "zoho.com",
}

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")
PHONE_RE = re.compile(r"^\+?[0-9][0-9 ()./-]{5,}$")
DATE_RE = re.compile(r"^\d{4}(-\d{2}(-\d{2})?)?$")
MAX_EVIDENCE_WORDS = 25
REVIEWER_FIELDS = ("contact_check", "verification_status", "verification_source_url",
                   "verified_on", "verification_notes")

# Set by the head reviewer, never by the agent that found the lead.
VERIFICATION_STATUSES = ("Verified", "Partly verified", "Claim only", "Could not confirm")
CONTACT_CHECKS = ("found on page", "not found", "not checked")
ISO_REGISTER_HINTS = ("iafcertsearch.org",)

# Sites many unrelated companies share. A website on one of these never merges records.
SHARED_HOSTS = {
    "indiamart.com", "dir.indiamart.com", "tradeindia.com", "exportersindia.com", "alibaba.com",
    "made-in-china.com", "globalsources.com", "indotrading.com", "justdial.com", "sites.google.com",
    "wixsite.com", "blogspot.com", "wordpress.com", "business.site", "linktr.ee",
}
RESERVED_SHEETS = {"about this file", "sources", "call list", "trips", "market updates"}
TEXT_FIELDS = (
    "kind", "company", "country", "city", "state", "sector", "requirements", "claim_evidence",
    "claim_source_url", "cert_or_audit_date", "contact_person", "contact_role", "website", "contact_page",
    "contact_source_url", "date_seen", "notes", "contact_check", "verification_status",
    "verification_source_url", "verified_on", "verification_notes",
    "cert_expiry", "cert_expiry_source_url", "listed_by_buyers_source_url", "buyer_type",
    "trigger_type", "trigger_detail", "trigger_source_url", "trigger_date",
    "worker_count", "product_type", "email_check",
    "iso_certification_body", "iso_certification_body_source_url",
)
EMAIL_CHECKS = ("mail server found", "no mail server found", "domain not found", "free-mail provider", "not checked")
LIST_FIELDS = ("standards", "phones", "emails", "listed_by_buyers")
URL_FIELDS = ("claim_source_url", "contact_source_url", "website", "contact_page", "verification_source_url",
              "cert_expiry_source_url", "listed_by_buyers_source_url", "trigger_source_url",
              "iso_certification_body_source_url")
# Older field names still accepted.
FIELD_ALIASES = {"supplies_brands": "listed_by_buyers", "brand_link_source_url": "listed_by_buyers_source_url"}
BUYER_TYPES = ("brand", "retailer", "buying house", "sourcing office")
TRIGGER_TYPES = {
    "new supplier listing": "factory",   # newly added to a buyer's published supplier list
    "compliance hiring": "any",          # a compliance job on the company's own careers page
    "buyer mandate": "brand",            # stated in the buyer's own public sourcing policy
}
TRIGGER_FRESH_DAYS = 120
REVIEW_METHODS = ("separate agent", "self-review")

# Follow-up columns are for the user. build --keep-followups carries them into a rebuilt workbook.
FOLLOWUP_COLUMNS = [
    ("_fu_owner", "Owner"),
    ("_fu_status", "Status"),
    ("_fu_last", "Last contact"),
    ("_fu_next_step", "Next step"),
    ("_fu_next_date", "Next follow-up"),
]
FOLLOWUP_STATUSES = ("Not contacted", "Pitched", "Contacted", "Replied", "Meeting booked", "Quoted", "Won",
                     "Lost", "Do not contact")
# Leads with these statuses are already in the user's pipeline (or opted out): the call list and the
# weekly new-leads file never show them again.
IN_PIPELINE = {"pitched", "contacted", "replied", "meeting booked", "quoted", "won", "do not contact"}
CALL_LIST_SIZE = 10
TRIP_POOL_SIZE = 30  # the best leads grouped into travel clusters on the Trips sheet
# Follow-up drafts stop once the lead has answered, decided or opted out.
FOLLOWUPS_STOP = {"replied", "meeting booked", "quoted", "won", "lost", "do not contact"}
CHECKLISTS_FILE = ROOT / "config" / "checklists.json"
STANDARDS_SOURCES_FILE = ROOT / "config" / "standards_sources.json"
HOT_FROM_DAYS, HOT_TO_DAYS = 90, 183  # "hot" = certificate expires in about 3 to 6 months

# Lead score, 0 to 100. Could not confirm always scores 0.
SCORE_VERIFICATION = {"Verified": 40, "Partly verified": 30, "Claim only": 20}
SCORE_EXPIRY = {"Hot": 30, "Soon": 20, "Expired": 10}
SCORE_RENEWAL = {"due": 25, "coming up": 20, "current": 10, "lapsed": 5}
SCORE_TRIGGER = 15
CROSS_SELL_HAVE = {"ISO 9001", "WRAP"}
SOCIAL_AUDITS = {"SMETA 2-pillar", "SMETA 4-pillar", "SMETA (scope unknown)", "SLCP"}
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


class InputError(ValueError):
    """A problem with the user's input that should be reported without a traceback."""
USER_AGENT = "salesman-skill (+https://github.com/sachinimrana-ui/salesman)"

FACTORY_COLUMNS = [
    ("company", "Company"),
    ("verification_status", "Verification status"),
    ("_score", "Lead score"),
    ("_score_why", "Why this score"),
    ("_change", "Change since last workbook"),
    ("_trigger", "Buying trigger"),
    ("_cross_sell", "Cross-sell"),
    ("_combined", "Combined-audit break-up"),
    ("_std_change", "Scheme change (owner's own site)"),
    ("_hub", "Hub / travel cluster"),
    ("country", "Country"),
    ("city", "City"),
    ("state", "State / province"),
    ("sector", "Sector"),
    ("product_type", "Products (as published)"),
    ("worker_count", "Workers (as published)"),
    ("standards", "Standards claimed"),
    ("cert_or_audit_date", "Date published by company"),
    ("_renewal", "Renewal window"),
    ("cert_expiry", "Certificate expiry"),
    ("iso_certification_body", "ISO certification body (public record)"),
    ("_expiry_flag", "Expiry priority"),
    ("listed_by_buyers", "Listed by buyers (published)"),
    ("_brand_links", "What those buyers require"),
    ("contact_person", "Contact person (as published)"),
    ("contact_role", "Role"),
    ("phones", "Phone(s)"),
    ("emails", "Email(s)"),
    ("email_check", "Email domain check"),
    ("website", "Website"),
    ("claim_evidence", "Evidence (quote)"),
    ("claim_source_url", "Claim source"),
    ("contact_source_url", "Contact source"),
    ("contact_check", "Contact on cited page"),
    ("verification_source_url", "Verified against"),
    ("verified_on", "Verified on"),
    ("verification_notes", "Reviewer notes"),
    ("date_seen", "Date seen"),
    ("notes", "Notes"),
    ("_draft", "Outreach draft (edit, then send it yourself)"),
    ("_whatsapp", "WhatsApp draft (edit, then send it yourself)"),
    ("_fu_day5", "Follow-up day 5 (email draft)"),
    ("_fu_day12", "Follow-up day 12 (WhatsApp draft)"),
    ("_fu_dates", "Follow-up dates"),
    *FOLLOWUP_COLUMNS,
]

BRAND_COLUMNS = [
    ("company", "Brand / buyer"),
    ("verification_status", "Verification status"),
    ("_score", "Lead score"),
    ("_score_why", "Why this score"),
    ("_change", "Change since last workbook"),
    ("_trigger", "Buying trigger"),
    ("_std_change", "Scheme change (owner's own site)"),
    ("buyer_type", "Buyer type"),
    ("country", "Sourcing country"),
    ("sector", "Sector"),
    ("requirements", "What they require of suppliers"),
    ("standards", "Schemes named"),
    ("_linked_factories", "Factories here that list them"),
    ("contact_page", "Supplier / sourcing contact page"),
    ("phones", "Phone(s)"),
    ("emails", "Email(s)"),
    ("claim_source_url", "Requirement source"),
    ("contact_source_url", "Contact source"),
    ("contact_check", "Contact on cited page"),
    ("verification_source_url", "Verified against"),
    ("verified_on", "Verified on"),
    ("verification_notes", "Reviewer notes"),
    ("date_seen", "Date seen"),
    ("notes", "Notes"),
    ("_draft", "Outreach draft (edit, then send it yourself)"),
    ("_whatsapp", "WhatsApp draft (edit, then send it yourself)"),
    ("_fu_day5", "Follow-up day 5 (email draft)"),
    ("_fu_day12", "Follow-up day 12 (WhatsApp draft)"),
    ("_fu_dates", "Follow-up dates"),
    *FOLLOWUP_COLUMNS,
]


# --------------------------------------------------------------------------
# Loading and normalising

def read_json(path: str | Path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise InputError(f"{path}: file not found")
    except json.JSONDecodeError as exc:
        raise InputError(f"{path}: not valid JSON (line {exc.lineno}, column {exc.colno}: {exc.msg})")


def split_records(data) -> tuple[list[dict], dict]:
    if isinstance(data, list):
        records, scope = data, {}
    elif isinstance(data, dict) and isinstance(data.get("records"), list):
        records, scope = data["records"], data.get("scope") or {}
    else:
        raise InputError("Input must be a list of records or an object with a 'records' list.")
    bad = [i + 1 for i, r in enumerate(records) if not isinstance(r, dict)]
    if bad:
        raise InputError(f"records {bad} are not JSON objects")
    if not isinstance(scope, dict):
        raise InputError("'scope' must be a JSON object")
    return records, scope


def load_records(path: str | Path) -> tuple[list[dict], dict]:
    return split_records(read_json(path))


def load_blocked_domains(path: Path = BLOCKED_DOMAINS_FILE) -> set[str]:
    """Read the blocked-domain list. A missing or empty list is an error, never a silent pass."""
    if not path.exists():
        raise InputError(f"blocked-domain list not found at {path}; refusing to run without it")
    out = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.split("#", 1)[0].strip().lower()
        if line:
            out.add(line)
    if not out:
        raise InputError(f"blocked-domain list at {path} is empty; refusing to run without it")
    return out


def host_of(url: str) -> str:
    host = urllib.parse.urlsplit(url).hostname or ""
    return host.lower().removeprefix("www.")


def is_blocked(url: str, blocked: set[str]) -> bool:
    host = host_of(url)
    return any(host == d or host.endswith("." + d) for d in blocked)


def as_list(value) -> list[str]:
    if value is None or value == "":
        return []
    if isinstance(value, str):
        return [v.strip() for v in re.split(r"[;,]", value) if v.strip()]
    return [str(v).strip() for v in value if str(v).strip()]


def canonical_standard(name: str) -> str | None:
    key = re.sub(r"\s+", " ", name.strip().lower())
    return ALLOWED_STANDARDS.get(key)


def normalise(rec: dict) -> dict:
    r = {k: (v.strip() if isinstance(v, str) else v) for k, v in rec.items()}
    for old, new in FIELD_ALIASES.items():
        if old in r:
            value = r.pop(old)
            if not r.get(new):
                r[new] = value
    r["kind"] = str(r.get("kind", "")).lower()
    for key in ("phones", "emails", "listed_by_buyers"):
        r[key] = as_list(r.get(key))
    r["emails"] = [e.lower() for e in r["emails"]]
    stds = []
    for s in as_list(r.get("standards")):
        c = canonical_standard(s) or s
        if c not in stds:
            stds.append(c)
    r["standards"] = stds
    return r


def fold(text) -> str:
    return unicodedata.normalize("NFKC", str(text or "")).casefold().strip()


def company_key(name: str) -> str:
    """A matching key for a company name. Works for any script, not only Latin letters."""
    n = fold(name)
    n = re.sub(r"\b(private|pvt|limited|ltd|llp|pt|tbk|inc|co|company|corp|corporation)\b\.?", " ", n)
    key = "".join(ch for ch in n if ch.isalnum())
    return key or re.sub(r"\s+", " ", fold(name))


def name_key(r: dict) -> str:
    return f"name:{company_key(r.get('company', ''))}|{fold(r.get('country'))}|{r.get('kind')}"


def web_key(r: dict) -> str | None:
    """Website key, only for a company's own home page on a host it does not share."""
    site = r.get("website")
    if not site:
        return None
    parts = urllib.parse.urlsplit(site)
    host = host_of(site)
    if not host or parts.path.strip("/") or any(host == h or host.endswith("." + h) for h in SHARED_HOSTS):
        return None
    return f"web:{host}|{r.get('kind')}"


def names_similar(a: str, b: str) -> bool:
    ka, kb = company_key(a), company_key(b)
    if not ka or not kb:
        return False
    return ka in kb or kb in ka or difflib.SequenceMatcher(None, ka, kb).ratio() >= 0.8


def record_keys(r: dict) -> set[str]:
    keys = {name_key(r)}
    w = web_key(r)
    if w:
        keys.add(w)
    return keys


# --------------------------------------------------------------------------
# Validation

def is_url(value: str) -> bool:
    parts = urllib.parse.urlsplit(value or "")
    return parts.scheme in ("http", "https") and bool(parts.hostname)


def validate_record(rec: dict, blocked: set[str], today: dt.date | None = None,
                    require_review: bool = True) -> tuple[list[str], list[str]]:
    today = today or dt.date.today()
    rec = {FIELD_ALIASES.get(k, k): v for k, v in rec.items()}
    type_errors = [f"'{f}' must be text" for f in TEXT_FIELDS
                   if rec.get(f) is not None and not isinstance(rec.get(f), str)]
    type_errors += [f"'{f}' must be a list of text or one text value" for f in LIST_FIELDS
                    if rec.get(f) is not None and not (
                        isinstance(rec.get(f), str)
                        or (isinstance(rec.get(f), list) and all(isinstance(x, str) for x in rec[f])))]
    if type_errors:
        return type_errors, []
    r = normalise(rec)
    errors: list[str] = []
    warnings: list[str] = []

    if r["kind"] not in ("factory", "brand"):
        errors.append("kind must be 'factory' or 'brand'")
    for f in ("company", "country", "claim_source_url", "date_seen"):
        if not r.get(f):
            errors.append(f"missing {f}")

    if r["kind"] == "factory":
        if not r["standards"]:
            errors.append("factory needs at least one standard in 'standards'")
        if not r.get("claim_evidence"):
            errors.append("factory needs 'claim_evidence' (a short quote)")
    if r["kind"] == "brand" and not r.get("requirements"):
        errors.append("brand needs 'requirements'")

    for s in r["standards"]:
        if s not in set(ALLOWED_STANDARDS.values()):
            errors.append(f"unknown standard '{s}' (add it to ALLOWED_STANDARDS if it is real)")

    words = len(str(r.get("claim_evidence") or "").split())
    if words > MAX_EVIDENCE_WORDS:
        errors.append(f"claim_evidence is {words} words; keep quotes to {MAX_EVIDENCE_WORDS} or fewer")

    for f in URL_FIELDS:
        v = r.get(f)
        if not v:
            continue
        if not is_url(v):
            errors.append(f"{f} is not an http(s) URL")
        elif is_blocked(v, blocked):
            errors.append(f"{f} uses a blocked domain ({host_of(v)})")

    if (r["phones"] or r["emails"]) and not r.get("contact_source_url"):
        errors.append("phones or emails given without 'contact_source_url'")
    if r.get("contact_person") and not r.get("contact_source_url"):
        errors.append("contact_person given without 'contact_source_url'")

    for e in r["emails"]:
        if not EMAIL_RE.match(e):
            errors.append(f"email '{e}' does not look valid")
        elif e.split("@", 1)[1] in FREE_MAIL_DOMAINS:
            warnings.append(f"free-mail address '{e}': keep only if the company publishes it as its contact")
    for p in r["phones"]:
        if not PHONE_RE.match(p):
            errors.append(f"phone '{p}' does not look valid")

    for f in ("date_seen", "cert_or_audit_date"):
        v = r.get(f)
        if not v:
            continue
        if f == "date_seen":
            try:
                d = dt.date.fromisoformat(str(v))
            except ValueError:
                errors.append("date_seen must be YYYY-MM-DD")
                continue
            if d > today:
                errors.append("date_seen is in the future")
        else:
            d = parse_partial_date(str(v))
            if d is None:
                errors.append("cert_or_audit_date must be a real date as YYYY, YYYY-MM or YYYY-MM-DD")
            elif d > today:
                errors.append("cert_or_audit_date is in the future")
            else:
                windows = renewal_windows(r, today)
                if windows and all(w[1] == "lapsed" for w in windows):
                    warnings.append("cert_or_audit_date is more than two of the usual cycles old "
                                    "(config/renewal_cycles.json); the claim may be out of date")

    if r.get("cert_expiry"):
        try:
            exp = dt.date.fromisoformat(r["cert_expiry"])
        except ValueError:
            errors.append("cert_expiry must be a real date as YYYY-MM-DD")
        else:
            if not r.get("cert_expiry_source_url"):
                errors.append("cert_expiry needs 'cert_expiry_source_url' (the public register or certificate page)")
            if exp < today:
                warnings.append("certificate expired on " + r["cert_expiry"])
    if r["listed_by_buyers"] and not r.get("listed_by_buyers_source_url"):
        errors.append("listed_by_buyers needs 'listed_by_buyers_source_url' "
                      "(a buyer's published supplier list or an Open Supply Hub page)")
    if r["listed_by_buyers"] and r["kind"] != "factory":
        errors.append("listed_by_buyers is for factory records")
    if r.get("iso_certification_body"):
        if not r.get("iso_certification_body_source_url"):
            errors.append("iso_certification_body needs 'iso_certification_body_source_url' (a public certificate record)")
        if not any(x.startswith("ISO ") for x in r["standards"]):
            errors.append("iso_certification_body is only for ISO certificates; SMETA and SLCP auditors are not public")
    if r.get("email_check") and r["email_check"] not in EMAIL_CHECKS:
        errors.append(f"email_check must be one of: {', '.join(EMAIL_CHECKS)}")
    if r.get("email_check") == "domain not found":
        warnings.append("the email domain does not exist; the address will bounce")
    if r.get("buyer_type") and (r["kind"] != "brand" or r["buyer_type"] not in BUYER_TYPES):
        errors.append(f"buyer_type is for brand records and must be one of: {', '.join(BUYER_TYPES)}")
    errors += trigger_errors(r, today)

    if require_review:
        errors += verification_errors(r, warnings, today)

    if not r["phones"] and not r["emails"] and not r.get("contact_page"):
        warnings.append("no published contact found")
    return errors, warnings


_RENEWAL_CACHE: dict | None = None


def load_renewal_cycles(path: Path | None = None) -> dict:
    global _RENEWAL_CACHE
    if path is None and _RENEWAL_CACHE is not None:
        return _RENEWAL_CACHE
    data = read_json(path or RENEWAL_FILE)
    if not isinstance(data, dict) or not isinstance(data.get("cycles"), dict):
        raise InputError(f"{path or RENEWAL_FILE}: expected an object with a 'cycles' object")
    if path is None:
        _RENEWAL_CACHE = data
    return data


def months_between(d: dt.date, today: dt.date) -> int:
    return (today.year - d.year) * 12 + today.month - d.month - (1 if today.day < d.day else 0)


RENEWAL_ORDER = {"due": 0, "coming up": 1, "lapsed": 2, "current": 3}


def renewal_windows(r: dict, today: dt.date | None = None, cycles: dict | None = None) -> list[tuple[str, str, int]]:
    """(standard, window, months since) for each claimed standard that has a usual cycle.

    Windows, for a cycle of c months: current, coming up (the 3 months before c),
    due (c up to 2c, e.g. 12 to 23 months for a yearly scheme), lapsed (2c or more).
    """
    today = today or dt.date.today()
    d = parse_partial_date(str(r.get("cert_or_audit_date") or ""))
    if d is None or d > today:
        return []
    cfg = cycles or load_renewal_cycles()
    before = cfg.get("windows", {}).get("coming_up_months_before", 3)
    until = cfg.get("windows", {}).get("due_until_cycles", 2)
    m = months_between(d, today)
    out = []
    for std in r.get("standards") or []:
        c = (cfg["cycles"].get(std) or {}).get("months")
        if not c:
            continue
        window = ("current" if m < c - before else "coming up" if m < c else
                  "due" if m < c * until else "lapsed")
        out.append((std, window, m))
    return sorted(out, key=lambda w: RENEWAL_ORDER[w[1]])


def renewal_text(r: dict, today: dt.date | None = None) -> str:
    windows = renewal_windows(r, today)
    if not windows:
        return ""
    std, window, m = windows[0]
    return f"{std}: renewal {window} ({m} months since the published date)"


def parse_partial_date(v: str) -> dt.date | None:
    """Parse YYYY, YYYY-MM or YYYY-MM-DD into the earliest real date it can mean, or None."""
    if not DATE_RE.match(v):
        return None
    parts = [int(x) for x in v.split("-")] + [1, 1]
    try:
        return dt.date(parts[0], parts[1], parts[2])
    except ValueError:
        return None


def trigger_errors(r: dict, today: dt.date) -> list[str]:
    fields = ("trigger_type", "trigger_source_url", "trigger_date")
    if not any(r.get(f) for f in fields + ("trigger_detail",)):
        return []
    errors = [f"buying trigger needs '{f}'" for f in fields if not r.get(f)]
    kind_for = TRIGGER_TYPES.get(r.get("trigger_type") or "")
    if r.get("trigger_type") and kind_for is None:
        errors.append(f"trigger_type must be one of: {', '.join(TRIGGER_TYPES)}")
    elif kind_for not in (None, "any") and r["kind"] != kind_for:
        errors.append(f"'{r['trigger_type']}' triggers are for {kind_for} records")
    if r.get("trigger_type") == "compliance hiring":
        own = host_of(r.get("website") or "")
        src = host_of(r.get("trigger_source_url") or "")
        if not own:
            errors.append("a compliance-hiring trigger needs 'website', to show the job is on the company's own site")
        elif src and not (src == own or src.endswith("." + own)):
            errors.append("a compliance-hiring trigger must come from the company's own careers page, not a job board")
    if r.get("trigger_date"):
        try:
            if dt.date.fromisoformat(r["trigger_date"]) > today:
                errors.append("trigger_date is in the future")
        except ValueError:
            errors.append("trigger_date must be YYYY-MM-DD")
    return errors


def verification_errors(r: dict, warnings: list[str], today: dt.date) -> list[str]:
    """Rules for the head reviewer's verdict. Every record must carry one."""
    errors: list[str] = []
    status = r.get("verification_status")
    has_contact = bool(r["phones"] or r["emails"])
    check = r.get("contact_check") or "not checked"

    if not status:
        return ["missing verification_status: the head reviewer must set one before the file is built"]
    if status not in VERIFICATION_STATUSES:
        return [f"verification_status must be one of: {', '.join(VERIFICATION_STATUSES)}"]
    if check not in CONTACT_CHECKS:
        errors.append(f"contact_check must be one of: {', '.join(CONTACT_CHECKS)}")

    v = r.get("verified_on")
    if v:
        try:
            if dt.date.fromisoformat(str(v)) > today:
                errors.append("verified_on is in the future")
        except ValueError:
            errors.append("verified_on must be YYYY-MM-DD")

    if status in ("Verified", "Partly verified"):
        if not r.get("verification_source_url"):
            errors.append(f"'{status}' needs verification_source_url (the independent source checked)")
        if not v:
            errors.append(f"'{status}' needs verified_on")

    if status == "Verified":
        own = host_of(r.get("website") or "")
        src = host_of(r.get("verification_source_url") or "")
        if r["kind"] == "factory" and not own:
            errors.append("'Verified' factory needs 'website', so the reviewer's source can be shown to be independent")
        if own and src and (src == own or src.endswith("." + own) or own.endswith("." + src)):
            errors.append("'Verified' needs a source other than the company's own website")
        claim = host_of(r.get("claim_source_url") or "")
        if r["kind"] == "factory" and own and claim and (claim == own or claim.endswith("." + own)) and src == claim:
            errors.append("'Verified' cannot rest on the company's own claim page")

    if status in ("Verified", "Claim only") and has_contact and check != "found on page":
        errors.append(f"'{status}' needs every phone and email found on its cited page "
                      "(contact_check 'found on page'); otherwise use 'Partly verified' or 'Could not confirm'")
        iso = [x for x in r["standards"] if x.startswith("ISO ")]
        if iso and not any(h in src for h in ISO_REGISTER_HINTS):
            warnings.append("ISO marked Verified without IAF CertSearch: make sure the source is an accredited register")

    if status in ("Could not confirm", "Partly verified") and not r.get("verification_notes"):
        errors.append(f"'{status}' needs verification_notes saying what could not be confirmed")
    if has_contact and check == "not found" and status not in ("Could not confirm", "Partly verified"):
        errors.append("a contact was not found on its cited page, so status must be 'Partly verified' or 'Could not confirm'")
    return errors


def validate_all(records: list[dict], blocked: set[str] | None = None, today: dt.date | None = None,
                 require_review: bool = True) -> tuple[list[str], list[str]]:
    blocked = load_blocked_domains() if blocked is None else blocked
    errors, warnings = [], []
    for i, rec in enumerate(records):
        label = f"record {i + 1} ({rec.get('company', '?')})"
        e, w = validate_record(rec, blocked, today, require_review)
        errors += [f"{label}: {m}" for m in e]
        warnings += [f"{label}: {m}" for m in w]
    return errors, warnings


# --------------------------------------------------------------------------
# De-duplication

STATUS_RANK = {s: i for i, s in enumerate(VERIFICATION_STATUSES)}
CHECK_RANK = {"found on page": 0, "not checked": 1, "not found": 2}


def merge(a: dict, b: dict) -> dict:
    """Merge two records for one company. Keeps the weaker verification verdict."""
    out = dict(a)
    for k, v in b.items():
        if isinstance(v, list):
            out[k] = list(dict.fromkeys((out.get(k) or []) + v))
        elif v and not out.get(k):
            out[k] = v
        elif k == "notes" and v and v not in str(out.get(k)):
            out[k] = f"{out[k]}; {v}"
    if b.get("date_seen", "") > a.get("date_seen", ""):
        out["date_seen"] = b["date_seen"]
    sa, sb = a.get("verification_status"), b.get("verification_status")
    if sa and sb and sa != sb:
        weaker = max(sa, sb, key=lambda x: STATUS_RANK.get(x, len(STATUS_RANK)))
        out["verification_status"] = weaker
        note = f"merged from two records ({sa} / {sb}); review again"
        out["verification_notes"] = f"{out['verification_notes']}; {note}" if out.get("verification_notes") else note
    ca, cb = a.get("contact_check"), b.get("contact_check")
    if ca and cb:
        out["contact_check"] = max(ca, cb, key=lambda x: CHECK_RANK.get(x, 1))
    return out


def find_match(rec: dict, result: list[dict], index: dict[str, int]) -> int | None:
    """Same name and country always matches. Same home page matches only if the names are close."""
    hit = index.get(name_key(rec))
    if hit is not None:
        return hit
    w = web_key(rec)
    if w and w in index and names_similar(rec.get("company", ""), result[index[w]].get("company", "")):
        return index[w]
    return None


def dedupe(records: list[dict]) -> list[dict]:
    result: list[dict] = []
    index: dict[str, int] = {}
    for rec in map(normalise, records):
        hit = find_match(rec, result, index)
        if hit is None:
            result.append(rec)
            pos = len(result) - 1
        else:
            result[hit] = merge(result[hit], rec)
            pos = hit
        for k in record_keys(result[pos]):
            index.setdefault(k, pos)
    return result


def split_for_review(rows: list[dict]) -> tuple[list[dict], dict[str, str], int]:
    """Give the head reviewer records without the finder's notes or any verdict.

    Returns the records for review, the finder's notes keyed by company, and how
    many reviewer fields the finder had filled in (and that were removed).
    """
    review, notes, removed = [], {}, 0
    for r in rows:
        clean = {k: v for k, v in r.items() if k != "notes" and k not in REVIEWER_FIELDS}
        removed += sum(1 for k in REVIEWER_FIELDS if r.get(k))
        if r.get("notes"):
            notes[name_key(r)] = r["notes"]
        review.append(clean)
    return review, notes, removed


def attach_notes(rows: list[dict], notes: dict[str, str]) -> list[dict]:
    out = []
    for r in rows:
        n = notes.get(name_key(r))
        if n and n not in str(r.get("notes") or ""):
            r = {**r, "notes": f"{r['notes']}; {n}" if r.get("notes") else n}
        out.append(r)
    return out


# --------------------------------------------------------------------------
# Hub query packs

HUBS_FILE = ROOT / "config" / "hubs.json"


def load_hubs(path: Path = HUBS_FILE) -> list[dict]:
    data = read_json(path)
    if not isinstance(data, dict) or not isinstance(data.get("hubs"), list):
        raise InputError(f"{path}: expected an object with a 'hubs' list")
    return data["hubs"]


def hub_queries(name: str, standards: list[str], hubs: list[dict] | None = None) -> list[str]:
    """Search queries for one hub: English first, then the local language."""
    hubs = load_hubs() if hubs is None else hubs
    hub = next((h for h in hubs if fold(h["name"]) == fold(name)), None)
    if hub is None:
        raise InputError(f"unknown hub '{name}'; run 'queries' without --hub to list them")
    out = []
    for std in standards:
        for sector in hub["sectors"]:
            out.append(f'"{std}" {sector} manufacturer {hub["name"]}')
            out.append(f'"{std}" {sector} factory {hub["name"]} {hub["country"]} certifications')
    for std in standards:
        for term in hub.get("local_terms", []):
            out.append(f'"{std}" {term} {hub.get("local_name", hub["name"])}')
    for term in hub.get("local_audit_terms", []):
        out.append(f'{term} {hub.get("local_name", hub["name"])}')
    return list(dict.fromkeys(out))


# --------------------------------------------------------------------------
# Sales helpers

def expiry_flag(r: dict, today: dt.date | None = None) -> str:
    """Priority from a published certificate expiry date."""
    if not r.get("cert_expiry") or not r.get("cert_expiry_source_url"):
        return ""
    try:
        days = (dt.date.fromisoformat(r["cert_expiry"]) - (today or dt.date.today())).days
    except ValueError:
        return ""
    if days < 0:
        return "Expired: check status"
    if days < HOT_FROM_DAYS:
        return "Soon: under 3 months"
    if days <= HOT_TO_DAYS:
        return "Hot: 3 to 6 months"
    return ""


def link_context(records: list[dict]) -> dict:
    """Index brands and which factories in the same file list them."""
    brands = {fold(r["company"]): r for r in records if r["kind"] == "brand"}
    factories_by_brand: dict[str, list[str]] = {}
    for r in records:
        if r["kind"] == "factory":
            for b in r.get("listed_by_buyers") or []:
                factories_by_brand.setdefault(fold(b), []).append(r["company"])
    return {"brands": brands, "factories_by_brand": factories_by_brand}


def brand_links(r: dict, ctx: dict) -> str:
    parts = []
    for b in r.get("listed_by_buyers") or []:
        brand = ctx["brands"].get(fold(b))
        if brand:
            need = "; ".join(brand.get("standards") or []) or brand.get("requirements", "")
            parts.append(f"{b}: {need}")
    return " | ".join(parts)


def cross_sell(r: dict) -> str:
    """Factories that hold ISO 9001 or WRAP, or are Sedex members, but publish no SMETA or SLCP audit."""
    have = set(r.get("standards") or [])
    if r.get("kind") != "factory" or have & SOCIAL_AUDITS:
        return ""
    parts = sorted(have & CROSS_SELL_HAVE) + (["Sedex membership"] if "Sedex member" in have else [])
    if "amfori BSCI" in have:
        # amfori stopped combined audits on 1 December 2025 (config/market_rules.json).
        parts.append("amfori BSCI (combined audits ended Dec 2025)")
    return f"Has {', '.join(parts)}, no SMETA or SLCP audit published" if parts else ""


def combined_audit_flag(r: dict) -> str:
    """amfori BSCI plus another social scheme: amfori has run single-scheme audits only since 1 December 2025."""
    have = set(r.get("standards") or [])
    if r.get("kind") != "factory" or "amfori BSCI" not in have:
        return ""
    others = [x for x in r.get("standards") or [] if x in SOCIAL_AUDITS | {"WRAP", "SA8000"}]
    if not others:
        return ""
    return (f"Claims amfori BSCI and {', '.join(others)}: amfori has run single-scheme audits only since "
            "1 December 2025, so these may now need separate audits")


# --------------------------------------------------------------------------
# Standards watch: new versions and rule changes, from scheme owners' own sites

STANDARD_UPDATE_STATUSES = ("Confirmed", "Date not announced", "Rejected")
STANDARD_FIELDS = ("scheme", "change", "source_url", "checked_on", "published_on", "effective_date",
                   "evidence", "status", "review_method", "reviewer_notes")
SCORE_STANDARD = 10
STANDARD_PITCH_WINDOW = (-180, 365)  # days from the change's start date: 180 days after to a year before
STANDARD_RECHECK_DAYS = 90
_SOURCES_CACHE: dict | None = None


def load_standards_sources(path: Path | None = None) -> dict:
    """Scheme -> owner, official domains, watch pages, the lead standards it affects and search terms."""
    global _SOURCES_CACHE
    if path is None and _SOURCES_CACHE is not None:
        return _SOURCES_CACHE
    data = read_json(path or STANDARDS_SOURCES_FILE)
    schemes = data.get("schemes") if isinstance(data, dict) else None
    if not isinstance(schemes, dict) or not schemes:
        raise InputError(f"{path or STANDARDS_SOURCES_FILE}: expected an object with 'schemes'")
    for name, info in schemes.items():
        for key in ("owner", "official_domains", "watch_pages", "affects"):
            if not info.get(key):
                raise InputError(f"standards sources: {name} has no '{key}'")
    if path is None:
        _SOURCES_CACHE = schemes
    return schemes


def is_official_source(url: str, domains: list[str]) -> bool:
    """True only for an http(s) page on one of the owner's own domains or their subdomains."""
    try:
        parts = urllib.parse.urlsplit(str(url).strip())
        host = (parts.hostname or "").rstrip(".").lower()
    except ValueError:
        return False
    if parts.scheme not in ("http", "https") or not host or parts.username or parts.password:
        return False
    return any(host == d.lower() or host.endswith("." + d.lower()) for d in domains)


def _iso_date(value) -> dt.date | None:
    try:
        return dt.date.fromisoformat(str(value))
    except ValueError:
        return None


def load_standard_updates(path: str | Path) -> list[dict]:
    data = read_json(path)
    items = data.get("updates") if isinstance(data, dict) else data
    if not isinstance(items, list) or not all(isinstance(u, dict) for u in items):
        raise InputError(f"{path}: expected a list of updates, or an object with 'updates'")
    return items


def validate_standard_update(u: dict, sources: dict, today: dt.date | None = None,
                             require_review: bool = True) -> tuple[list[str], list[str]]:
    """Errors and warnings for one scheme change. Only the owner's own site counts as its source."""
    today = today or dt.date.today()
    errors, warnings = [], []
    name = f"{u.get('scheme') or '?'}: {str(u.get('change') or '?')[:60]}"
    scheme = u.get("scheme")
    if scheme not in sources:
        errors.append(f"{name}: scheme must be one of {', '.join(sources)} (config/standards_sources.json)")
        return errors, warnings
    info = sources[scheme]
    change = str(u.get("change") or "").strip()
    if not change:
        errors.append(f"{name}: 'change' is empty; say in your own words what changed")
    elif len(change) > 200 or re.search(r"https?://|www\.", change):
        errors.append(f"{name}: keep 'change' to one short sentence with no links (200 characters at most)")
    if not is_official_source(u.get("source_url") or "", info["official_domains"]):
        errors.append(f"{name}: source_url must be a page on {info['owner']}'s own site "
                      f"({', '.join(info['official_domains'])}); news sites, blogs and look-alike domains don't count")
    checked = _iso_date(u.get("checked_on"))
    if not checked:
        errors.append(f"{name}: checked_on must be a date (YYYY-MM-DD)")
    elif checked > today:
        errors.append(f"{name}: checked_on {checked} is in the future")
    elif (today - checked).days > STANDARD_RECHECK_DAYS:
        warnings.append(f"{name}: checked {(today - checked).days} days ago; check the owner's page again")
    for key in ("published_on", "effective_date"):
        if u.get(key) and not _iso_date(u[key]):
            errors.append(f"{name}: {key} must be a full date (YYYY-MM-DD) taken from the owner's page")
    evidence = str(u.get("evidence") or "").strip()
    if len(evidence.split()) > MAX_EVIDENCE_WORDS:
        errors.append(f"{name}: evidence is a short quote of at most {MAX_EVIDENCE_WORDS} words")
    status = u.get("status")
    if not status:
        if require_review:
            errors.append(f"{name}: no status; the head reviewer must check it on the owner's page first")
    elif status not in STANDARD_UPDATE_STATUSES:
        errors.append(f"{name}: status must be one of {', '.join(STANDARD_UPDATE_STATUSES)}")
    elif status == "Confirmed":
        if not _iso_date(u.get("effective_date")):
            errors.append(f"{name}: Confirmed needs the start date the owner's own page gives; "
                          "with no official date use 'Date not announced'")
        if not evidence:
            errors.append(f"{name}: Confirmed needs a short quote from the owner's page as evidence")
        if u.get("review_method") not in REVIEW_METHODS:
            errors.append(f"{name}: review_method must be one of {', '.join(REVIEW_METHODS)}")
    elif status == "Date not announced" and u.get("effective_date"):
        errors.append(f"{name}: 'Date not announced' can't carry an effective_date")
    return errors, warnings


def validate_standard_updates(updates: list[dict], sources: dict | None = None, today: dt.date | None = None,
                              require_review: bool = True) -> tuple[list[str], list[str]]:
    sources = sources or load_standards_sources()
    errors, warnings = [], []
    for u in updates:
        e, w = validate_standard_update(u, sources, today, require_review)
        errors += e
        warnings += w
    return errors, warnings


def usable_updates(updates: list[dict], sources: dict | None = None, today: dt.date | None = None) -> list[dict]:
    """Changes safe to pitch on: Confirmed by the head reviewer, with an official start date, and valid."""
    sources = sources or load_standards_sources()
    return [u for u in updates if u.get("status") == "Confirmed"
            and not validate_standard_update(u, sources, today)[0]]


def apply_standard_updates(records: list[dict], updates: list[dict], sources: dict | None = None,
                           today: dt.date | None = None) -> dict[int, int]:
    """Attach each usable change to the leads whose claimed standards it affects. Returns leads per update."""
    sources = sources or load_standards_sources()
    usable = usable_updates(updates, sources, today)
    affected: dict[int, int] = {}
    for r in records:
        have = set(r.get("standards") or [])
        r["_std_changes"] = [u for u in usable if have & set(sources[u["scheme"]]["affects"])]
        for u in r["_std_changes"]:
            affected[id(u)] = affected.get(id(u), 0) + 1
    return affected


def fresh_standard_changes(r: dict, today: dt.date | None = None) -> list[dict]:
    """Changes that start within a year or started in the last 180 days: the window when factories prepare."""
    today = today or dt.date.today()
    lo, hi = STANDARD_PITCH_WINDOW
    return [u for u in r.get("_std_changes") or []
            if lo <= (dt.date.fromisoformat(u["effective_date"]) - today).days <= hi]


def standard_change_text(r: dict) -> str:
    sources = load_standards_sources()
    return "; ".join(f"{u['scheme']}: {u['change']} (from {u['effective_date']}, "
                     f"per {sources[u['scheme']]['owner']})" for u in r.get("_std_changes") or [])


def standard_change_sentence(u: dict, today: dt.date | None = None) -> str:
    """One draft sentence built only from reviewed fields, never from the page's own wording."""
    today = today or dt.date.today()
    owner = load_standards_sources()[u["scheme"]]["owner"]
    when = "from" if dt.date.fromisoformat(u["effective_date"]) > today else "since"
    return (f"{owner} has announced a change to {u['scheme']}, {when} {u['effective_date']}: "
            f"{u['change'].rstrip('.')}. We can help you prepare for it. "
            f"[Check {u['source_url']} before sending.] ")


def standards_queries(sources: dict | None = None) -> list[str]:
    """Web searches limited to each owner's own site, for the standards scout."""
    sources = sources or load_standards_sources()
    out = []
    for scheme, info in sources.items():
        for domain in info["official_domains"]:
            for term in info.get("search_terms") or [scheme]:
                out.append(f"site:{domain} {term}")
    return out


class _LinkTexts(HTMLParser):
    """Collect the text of links on a news index page: its headlines."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.depth, self.buf, self.texts = 0, [], []

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self.depth += 1
            self.buf = []

    def handle_endtag(self, tag):
        if tag == "a" and self.depth:
            self.depth -= 1
            text = re.sub(r"\s+", " ", " ".join(self.buf)).strip()
            if 20 <= len(text) <= 200:
                self.texts.append(text)

    def handle_data(self, data):
        if self.depth:
            self.buf.append(data)


def page_headlines(html: str) -> list[str]:
    p = _LinkTexts()
    p.feed(html)
    return list(dict.fromkeys(p.texts))


def standards_watch(state: dict, sources: dict | None = None, today: dt.date | None = None, fetcher=None,
                    robots=None, sleep: float = 3.0, blocked: set[str] | None = None,
                    resolver=None) -> tuple[dict, list[dict]]:
    """Read each owner's news page once and report headlines not seen on the last run.

    Headlines are page text, so they are leads for the scout to open, never facts or instructions.
    """
    sources = sources or load_standards_sources()
    today = today or dt.date.today()
    blocked = load_blocked_domains() if blocked is None else blocked
    resolver = resolver or _resolve
    new_state, report = dict(state), []
    first = True
    for scheme, info in sources.items():
        # Scheme owners' domains are blocked as lead sources (their platforms hold member data). The watch
        # reads only the public news pages listed in config, so it lifts the block for that owner alone;
        # a redirect anywhere else blocked is still refused.
        own = [d.lower() for d in info["official_domains"]]
        page_blocked = {b for b in blocked if not any(b == d or b.endswith("." + d) or d.endswith("." + b)
                                                      for d in own)}
        read = fetcher or (lambda u, pb=page_blocked: fetch(u, blocked=pb))
        allowed = robots or (lambda u, pb=page_blocked: robots_allowed(u, blocked=pb))
        for url in info["watch_pages"]:
            entry = {"scheme": scheme, "url": url, "new_headlines": []}
            if not is_official_source(url, info["official_domains"]):
                entry["result"] = "refused: not on the owner's own site"
                report.append(entry)
                continue
            try:
                check_url_safe(url, page_blocked, resolver)
                if not allowed(url):
                    entry["result"] = "skipped: robots.txt disallows it"
                    report.append(entry)
                    continue
                if not first and sleep:
                    time.sleep(sleep)
                first = False
                heads = page_headlines(read(url))
            except UnsafeURL as exc:
                entry["result"] = f"refused: {exc}"
                report.append(entry)
                continue
            except Exception as exc:  # network or parse failure
                entry["result"] = f"could not read ({type(exc).__name__})"
                report.append(entry)
                continue
            before = state.get(url)
            seen = set(before.get("headlines", [])) if before else set()
            entry["new_headlines"] = [h for h in heads if h not in seen] if before else []
            entry["result"] = ("first read: saved as the starting point" if not before
                               else f"{len(entry['new_headlines'])} new headline(s)")
            new_state[url] = {"scheme": scheme, "checked_on": today.isoformat(), "headlines": heads[:300]}
            report.append(entry)
    return new_state, report


_HUBS_CACHE: list[dict] | None = None


def hub_of(r: dict) -> str:
    """The industrial hub a lead's city belongs to (config/hubs.json), else its city."""
    global _HUBS_CACHE
    if _HUBS_CACHE is None:
        _HUBS_CACHE = load_hubs()
    city = fold(r.get("city"))
    if not city:
        return ""
    for h in _HUBS_CACHE:
        names = [h["name"], h.get("local_name", "")] + h.get("areas", [])
        if fold(r.get("country")) == fold(h["country"]) and city in {fold(n) for n in names if n}:
            return h["name"]
    return str(r.get("city"))


def trip_clusters(leads: list[dict], today: dt.date) -> list[dict]:
    """Group leads by hub or city, so one trip can cover several factories."""
    groups: dict[tuple[str, str], list[dict]] = {}
    for r in leads:
        hub = hub_of(r)
        if hub:
            groups.setdefault((r["country"], hub), []).append(r)
    out = []
    for (country, hub), rows in groups.items():
        rows = sorted(rows, key=lambda r: -lead_score(r, today)[0])
        out.append({"hub": hub, "country": country, "count": len(rows),
                    "top": lead_score(rows[0], today)[0],
                    "companies": "; ".join(f"{r['company']} ({lead_score(r, today)[0]})" for r in rows)})
    return sorted(out, key=lambda g: (-g["count"], -g["top"], g["hub"]))


def _as_date(value) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    try:
        return dt.date.fromisoformat(str(value).strip()[:10])
    except ValueError:
        return None


def followup_dates(last_contact) -> str:
    d = _as_date(last_contact)
    if not d:
        return "Fill in 'Last contact' when you send the first email"
    return f"Day 5: {(d + dt.timedelta(days=4)).isoformat()}; day 12: {(d + dt.timedelta(days=11)).isoformat()}"


def followup_day5(r: dict, today: dt.date | None = None, profile: dict | None = None) -> str:
    """Second touch: a short email nudge, only if there has been no reply."""
    if r.get("verification_status") == "Could not confirm":
        return ""
    profile = profile if profile is not None else load_seller_profile()
    greet = r.get("contact_person") or f"{r['company']} team"
    scheme = "social audit" if r["kind"] == "brand" else ("SMETA or SLCP" if cross_sell(r) else first_scheme(r))
    timing = ""
    windows = renewal_windows(r, today)
    if expiry_flag(r, today).startswith(("Hot", "Soon")):
        timing = f"With your certificate due around {r['cert_expiry']}, booking early usually gives more date options. "
    elif windows and windows[0][1] in ("due", "coming up"):
        timing = f"Your next {windows[0][0]} may be coming up, and booking early usually gives more date options. "
    return (
        f"Send only if there has been no reply.\n\n"
        f"Subject: Re: {scheme} audit support for {r['company']}\n\n"
        f"Hi {greet},\n\n"
        f"Just following up on my note about {scheme} audits. {timing}"
        f"I can also share a short readiness checklist if that would help.\n\n"
        f"If now isn't the right time, just say so and I won't follow up again.\n\n{_signoff(profile)}"
    )


def followup_day12(r: dict, profile: dict | None = None) -> str:
    """Third and last touch: one short WhatsApp message, only where the company publishes a phone number."""
    if r.get("verification_status") == "Could not confirm" or not r.get("phones"):
        return ""
    profile = profile if profile is not None else load_seller_profile()
    greet = r.get("contact_person") or f"{r['company']} team"
    return (f"Send only if there has been no reply. Hello {greet}, {profile.get('name') or '[your name]'} from "
            f"{profile.get('organisation') or '[your organisation]'} here, with one last short follow-up on your next "
            f"audit. Happy to share a quote or a readiness checklist whenever useful. If not, no problem, "
            f"I won't message again.")


def load_checklists(path: Path = CHECKLISTS_FILE) -> dict:
    data = read_json(path)
    if not isinstance(data, dict) or not isinstance(data.get("schemes"), dict):
        raise InputError(f"{path}: expected an object with 'general' and 'schemes'")
    return data


def checklist_scheme(r: dict, checklists: dict) -> str | None:
    """The scheme to prepare a factory for: the one it claims that has a checked checklist."""
    if r.get("kind") != "factory":
        return None
    return next((s for s in r.get("standards") or [] if s in checklists["schemes"]), None)


def checklist_markdown(r: dict, scheme: str, checklists: dict, profile: dict | None = None) -> str:
    profile = profile if profile is not None else load_seller_profile()
    info = checklists["schemes"][scheme]
    by = profile.get("organisation") or "[your organisation]"
    lines = [f"# {scheme} audit readiness checklist", "", f"For {r['company']}. Prepared by {by}.", "",
             "General preparation guidance, not the scheme's official checklist. Check the scheme owner's "
             "current documents before the audit.", "", f"## {checklists['general']['title']}", ""]
    lines += [f"- [ ] {item}" for item in checklists["general"]["items"]]
    lines += ["", f"## {scheme}", ""] + [f"- {n}" for n in info["notes"]]
    changes = [u for u in r.get("_std_changes") or [] if scheme in load_standards_sources()[u["scheme"]]["affects"]]
    if changes:
        lines += ["", "## Recent official changes", ""]
        lines += [f"- {u['change'].rstrip('.')} (from {u['effective_date']}; source: {u['source_url']}, "
                  f"checked {u['checked_on']})" for u in changes]
    lines += ["", f"Scheme notes checked on {info['checked_on']} against:"] + [f"- {u}" for u in info["sources"]]
    return "\n".join(lines) + "\n"


def checklist_filename(r: dict, scheme: str) -> str:
    slug = re.sub(r"[^\w-]+", "-", fold(r["company"])).strip("-")[:60] or "lead"
    return f"{slug}-{re.sub(r'[^A-Za-z0-9]+', '', scheme)}-checklist.md"


def write_checklists(records: list[dict], out_dir: str | Path, profile: dict | None = None,
                     updates: list[dict] | None = None) -> list[Path]:
    checklists = load_checklists()
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    written = []
    rows = dedupe(records)
    if updates:
        apply_standard_updates(rows, updates)
    for r in rows:
        scheme = checklist_scheme(r, checklists)
        if scheme and r.get("verification_status") != "Could not confirm":
            path = out / checklist_filename(r, scheme)
            path.write_text(checklist_markdown(r, scheme, checklists, profile), encoding="utf-8")
            written.append(path)
    return written


def why_now(r: dict, today: dt.date | None = None) -> str:
    """One line on why this lead may need an audit soon. An estimate from public dates, never a fact."""
    today = today or dt.date.today()
    reasons = []
    if trigger_is_fresh(r, today):
        reasons.append(trigger_text(r))
    flag = expiry_flag(r, today)
    if flag.startswith(("Hot", "Soon")):
        reasons.append(f"certificate expires {r['cert_expiry']} (published)")
    windows = renewal_windows(r, today)
    if windows and windows[0][1] in ("due", "coming up"):
        std, window, m = windows[0]
        reasons.append(f"{std} renewal {window}: last published date {m} months ago")
    if cross_sell(r):
        reasons.append(cross_sell(r))
    if combined_audit_flag(r):
        reasons.append("may need separate audits now that amfori has ended combined audits")
    for u in fresh_standard_changes(r, today):
        reasons.append(f"{u['scheme']} change from {u['effective_date']} (owner's own site): {u['change']}")
    return ("Estimate from public dates: " + "; ".join(reasons)) if reasons else ""


def best_contact(r: dict) -> str:
    """The published named contact if there is one, else the company's published contact."""
    emails = [e for e in r.get("emails") or []]
    if r.get("email_check") in ("no mail server found", "domain not found"):
        emails = []
    parts = []
    if r.get("contact_person"):
        parts.append(f"{r['contact_person']}" + (f" ({r['contact_role']})" if r.get("contact_role") else ""))
    parts += emails[:1] + (r.get("phones") or [])[:1]
    if not emails and not r.get("phones") and r.get("contact_page"):
        parts.append(r["contact_page"])
    return ", ".join(parts)


def whatsapp_draft(r: dict, today: dt.date | None = None, profile: dict | None = None) -> str:
    """A short message for the user to send personally, only where the company publishes a phone number."""
    if r.get("verification_status") == "Could not confirm" or not r.get("phones"):
        return ""
    profile = profile if profile is not None else load_seller_profile()
    who = profile.get("name") or "[your name]"
    org = profile.get("organisation") or "[your organisation]"
    greet = r.get("contact_person") or f"{r['company']} team"
    if r["kind"] == "brand":
        topic = f"social audits for your suppliers in {r['country']}"
    else:
        topic = f"your next {('SMETA or SLCP' if cross_sell(r) else first_scheme(r))} audit"
    return (f"Hello {greet}, this is {who} from {org}. I saw {r['company']}'s published details and wanted to ask "
            f"about {topic}. Could I share our schedule and a quote? If you'd rather not hear from me, "
            f"just say so and I won't message again.")


def trigger_text(r: dict) -> str:
    if not r.get("trigger_type"):
        return ""
    detail = f": {r['trigger_detail']}" if r.get("trigger_detail") else ""
    return f"{r['trigger_type'].capitalize()} ({r.get('trigger_date', '')}){detail}"


def trigger_is_fresh(r: dict, today: dt.date) -> bool:
    try:
        return 0 <= (today - dt.date.fromisoformat(str(r.get("trigger_date")))).days <= TRIGGER_FRESH_DAYS
    except ValueError:
        return False


def lead_score(r: dict, today: dt.date | None = None) -> tuple[int, str]:
    """One ranking from verification level, claim age, certificate expiry and cross-sell."""
    today = today or dt.date.today()
    status = r.get("verification_status")
    if status not in SCORE_VERIFICATION:
        return 0, "Could not confirm: check before using" if status == "Could not confirm" else "Not reviewed"
    score, why = SCORE_VERIFICATION[status], [f"{status} +{SCORE_VERIFICATION[status]}"]
    windows = renewal_windows(r, today)
    if windows:
        std, window, _ = windows[0]
        score, why = score + SCORE_RENEWAL[window], why + [f"{std} renewal {window} +{SCORE_RENEWAL[window]}"]
    else:
        score, why = score + 5, why + ["no renewal date +5"]
    flag = expiry_flag(r, today).split(":")[0]
    if flag in SCORE_EXPIRY:
        score, why = score + SCORE_EXPIRY[flag], why + [f"expiry {flag} +{SCORE_EXPIRY[flag]}"]
    if cross_sell(r):
        score, why = score + 10, why + ["cross-sell +10"]
    if combined_audit_flag(r):
        score, why = score + 10, why + ["combined-audit break-up +10"]
    if trigger_is_fresh(r, today):
        score, why = score + SCORE_TRIGGER, why + [f"buying trigger +{SCORE_TRIGGER}"]
    if fresh_standard_changes(r, today):
        score, why = score + SCORE_STANDARD, why + [f"scheme change +{SCORE_STANDARD}"]
    try:
        if (today - dt.date.fromisoformat(str(r.get("date_seen")))).days > 365:
            score, why = max(score - 10, 0), why + ["seen over a year ago -10"]
    except ValueError:
        pass
    return min(score, 100), "; ".join(why)


def first_scheme(r: dict) -> str:
    stds = r.get("standards") or []
    for pref in ("SMETA 4-pillar", "SMETA 2-pillar", "SMETA (scope unknown)", "SLCP", "amfori BSCI", "WRAP",
                 "SA8000"):
        if pref in stds:
            return pref
    return stds[0] if stds else "social compliance"


PROFILE_TEXT = ("name", "role", "organisation", "phone", "website")
PROFILE_LISTS = ("services", "regions", "qualifications", "accreditations")


def load_seller_profile(path: Path | None = None) -> dict:
    """Your own details for drafts. The .local file wins; drafts claim only what is listed."""
    path = path or (SELLER_PROFILE_LOCAL if SELLER_PROFILE_LOCAL.exists() else SELLER_PROFILE_FILE)
    if not Path(path).exists():
        return {}
    data = read_json(path)
    if not isinstance(data, dict):
        raise InputError(f"{path}: expected a JSON object")
    out: dict = {}
    for k in PROFILE_TEXT:
        if data.get(k) is not None and not isinstance(data[k], str):
            raise InputError(f"{path}: '{k}' must be text")
        out[k] = (data.get(k) or "").strip()
    for k in PROFILE_LISTS:
        v = data.get(k) or []
        if not isinstance(v, list) or not all(isinstance(x, str) for x in v):
            raise InputError(f"{path}: '{k}' must be a list of text")
        out[k] = [x.strip() for x in v if x.strip()]
    n = data.get("auditor_count")
    if n is not None and (not isinstance(n, int) or isinstance(n, bool) or n < 0):
        raise InputError(f"{path}: 'auditor_count' must be a whole number or null")
    out["auditor_count"] = n
    return out


def _who(profile: dict) -> str:
    return (f"I'm {profile.get('name') or '[your name]'}, {profile.get('role') or '[your role]'} at "
            f"{profile.get('organisation') or '[your organisation]'}.")


def _credentials(profile: dict) -> str:
    held = profile.get("qualifications", []) + profile.get("accreditations", [])
    return f" Our credentials: {'; '.join(held)}." if held else ""


def _signoff(profile: dict) -> str:
    return (f"{profile.get('name') or '[your name]'}\n"
            f"{profile.get('phone') or '[phone]'} | {profile.get('website') or '[website]'}")


def outreach_draft(r: dict, ctx: dict, today: dt.date | None = None, profile: dict | None = None) -> str:
    """A starting draft for the user to edit and send one at a time. Never sent by this tool.

    Claims about the sender come only from the seller profile; anything missing stays as a [placeholder].
    """
    if r.get("verification_status") == "Could not confirm":
        return "No draft: check this lead first."
    profile = profile if profile is not None else load_seller_profile()
    services = ", ".join(profile.get("services", [])) or "[the audits you offer]"
    regions = ", ".join(profile.get("regions", []))
    company = r["company"]
    greet = r.get("contact_person") or f"{company} team"
    if r["kind"] == "brand":
        need = "; ".join(r.get("standards") or []) or "social audits"
        team = (f"We have {profile['auditor_count']} auditors" if profile.get("auditor_count") else "Our team works")
        cover = f" covering {regions}" if regions else " in [regions]"
        return (
            f"Subject: Social audit capacity in {r['country']}\n\n"
            f"Hi {greet},\n\n"
            f"Your supplier requirements ask for {need} for suppliers in {r['country']}. {_who(profile)} "
            f"{team}{cover} and can take on {services} for your suppliers there.{_credentials(profile)}\n\n"
            f"Would it help if I sent our coverage and rates for {r['country']}?\n\n"
            f"If this isn't the right contact, a pointer to the right team would be appreciated, "
            f"and I won't follow up otherwise.\n\n{_signoff(profile)}"
        )
    claim_host = host_of(r.get("claim_source_url") or "")
    where = "your website" if claim_host and claim_host == host_of(r.get("website") or "") else claim_host or "your website"
    scheme = first_scheme(r)
    extra = ""
    if cross_sell(r):
        scheme = "SMETA or SLCP"
        extra = "Many buyers now also ask for a social audit such as SMETA or SLCP. "
    windows = renewal_windows(r, today)
    if expiry_flag(r, today).startswith("Hot"):
        extra += f"Your certificate is due for renewal around {r['cert_expiry']}, so this may be a good time to plan. "
    elif windows and windows[0][1] in ("due", "coming up"):
        extra += f"Your last {windows[0][0]} date was {r['cert_or_audit_date']}, so the next one may be coming up. "
    links = brand_links(r, ctx)
    if links:
        extra += f"Buyers that list you ask for {links.split(': ', 1)[1].split(' | ')[0]}. "
    for u in fresh_standard_changes(r, today)[:1]:
        extra += standard_change_sentence(u, today)
    stds = ", ".join(x for x in r.get("standards") or [] if x != "Sedex member")
    member = " and is a Sedex member" if "Sedex member" in (r.get("standards") or []) else ""
    works = f"works to {stds}{member}" if stds else "is a Sedex member"
    area = f" in {regions}" if regions else ""
    return (
        f"Subject: {scheme} audit support for {company}\n\n"
        f"Hi {greet},\n\n"
        f"I saw on {where} that {company} {works}. {extra}"
        f"{_who(profile)} We run {services} for {r.get('sector') or 'manufacturing'} suppliers{area}."
        f"{_credentials(profile)}\n\n"
        f"If you have an audit or verification coming up, I'd be glad to share our schedule and a quote."
        f"{_checklist_line(r)}\n\n"
        f"If this isn't useful, just reply and I won't contact you again.\n\n{_signoff(profile)}"
    )


def _checklist_line(r: dict) -> str:
    try:
        scheme = checklist_scheme(r, load_checklists())
    except InputError:
        return ""
    if not scheme:
        return ""
    return (f" I've attached a short {scheme} readiness checklist in case it helps. "
            f"[Attach {checklist_filename(r, scheme)} from the checklists command, or delete this sentence.]")


def read_followups(path: str | Path) -> dict[str, dict[str, object]]:
    """Follow-up columns from an earlier workbook, keyed by company, country and kind."""
    from openpyxl import load_workbook

    if not Path(path).exists():
        raise InputError(f"{path}: workbook to keep follow-ups from not found")
    labels = [label for _, label in FOLLOWUP_COLUMNS]
    out: dict[str, dict[str, object]] = {}
    for kind, row in iter_lead_rows(load_workbook(path, read_only=True)):
        kept = {k: row.get(k) for k in labels if row.get(k) not in (None, "")}
        if kept:
            out[name_key(lead_from_row(kind, row))] = kept
    return out


def iter_lead_rows(wb):
    """Yield (kind, {header: value}) for every lead row in a salesman workbook."""
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            continue
        if "Brand / buyer" in header:
            kind = "brand"
        elif "Company" in header and "Standards claimed" in header:
            kind = "factory"
        else:
            continue
        for values in rows:
            row = dict(zip(header, values))
            row["_sheet"] = ws.title
            if row.get("Brand / buyer" if kind == "brand" else "Company"):
                yield kind, row


def lead_from_row(kind: str, row: dict) -> dict:
    return {
        "kind": kind,
        "company": str(row.get("Brand / buyer" if kind == "brand" else "Company")),
        "country": str(row.get("Sourcing country" if kind == "brand" else "Country")
                       or row["_sheet"].removeprefix("Brands - ")),
        "website": str(row["Website"]) if row.get("Website") else None,
    }


PLAIN_PHONE_RE = re.compile(r"^\+\d[\d ]*$")


def csv_safe(value) -> str:
    """Stop a cell being read as a formula. A plain +digits phone number is left as it is."""
    text = "" if value is None else str(value)
    if text.startswith(FORMULA_PREFIXES) and not PLAIN_PHONE_RE.match(text):
        return "'" + text
    return text


CRM_PRESETS = ("generic", "hubspot", "pipedrive")


def _first(value) -> str:
    return str(value or "").split(";")[0].strip()


def _intl_phone(value) -> str:
    """HubSpot asks for +[country code][number]; only numbers already written with + are reformatted."""
    phone = _first(value)
    return "+" + re.sub(r"\D", "", phone) if phone.startswith("+") else phone


def _place(row: dict) -> str:
    country = row.get("Country") or row.get("Sourcing country") or ""
    return ", ".join(str(x) for x in (row.get("City"), row.get("State / province"), country) if x)


def crm_row(kind: str, row: dict, preset: str) -> dict:
    """Map one workbook row to a CRM preset. Extra columns can be mapped or skipped in the CRM's import screen."""
    name = row.get("Brand / buyer") if kind == "brand" else row.get("Company")
    lead_type = (row.get("Buyer type") or "brand") if kind == "brand" else "factory"
    common = {
        "Lead type": lead_type,
        "Lead score": row.get("Lead score"),
        "Verification status": row.get("Verification status"),
        "Standards": row.get("Standards claimed") or row.get("Schemes named"),
        "Renewal window": row.get("Renewal window"),
        "Buying trigger": row.get("Buying trigger"),
        "Claim source": row.get("Claim source") or row.get("Requirement source"),
        "Status": row.get("Status"),
        "Next follow-up": row.get("Next follow-up"),
    }
    if preset == "hubspot":
        # HubSpot companies: Name or Company domain name is required; the domain is the de-duplication key.
        return {
            "Name": name,
            "Company domain name": host_of(str(row.get("Website") or "")),
            "Phone Number": _intl_phone(row.get("Phone(s)")),
            "City": row.get("City"),
            "State/Region": row.get("State / province"),
            "Country/Region": row.get("Country") or row.get("Sourcing country"),
            **common,
        }
    if preset == "pipedrive":
        # Pipedrive: Organization name is mandatory; an address helps it avoid duplicates.
        person = row.get("Contact person (as published)") or ""
        return {
            "Organization name": name,
            "Organization address": _place(row),
            "Person name": person,
            "Person email": _first(row.get("Email(s)")) if person else "",
            "Person phone": _first(row.get("Phone(s)")) if person else "",
            "Company emails": "" if person else row.get("Email(s)"),
            "Company phones": "" if person else row.get("Phone(s)"),
            "Website": row.get("Website"),
            **common,
        }
    return {"Type": kind, "Sheet": row["_sheet"], **{k: v for k, v in row.items() if k and not k.startswith("_")}}


def export_csv(workbook: str | Path, out: str | Path, include_do_not_contact: bool = False,
               preset: str = "generic") -> tuple[int, int]:
    """Write every lead row of a workbook to one CSV for a CRM. Returns (written, skipped)."""
    import csv
    from openpyxl import load_workbook

    if preset not in CRM_PRESETS:
        raise InputError(f"preset must be one of: {', '.join(CRM_PRESETS)}")
    if not Path(workbook).exists():
        raise InputError(f"{workbook}: workbook not found")
    rows, headers = [], []
    skipped = 0
    for kind, row in iter_lead_rows(load_workbook(workbook, read_only=True)):
        if not include_do_not_contact and str(row.get("Status") or "").strip().casefold() == "do not contact":
            skipped += 1
            continue
        mapped = crm_row(kind, row, preset)
        for h in mapped:
            if h not in headers:
                headers.append(h)
        rows.append(mapped)
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(headers)
        for row in rows:
            w.writerow([csv_safe(row.get(h)) for h in headers])
    return len(rows), skipped


DEMO_DATE = dt.date(2026, 12, 20)
SAMPLE_FILE = ROOT / "examples" / "sample_leads.json"
DEMO_FILE = ROOT / "examples" / "demo-workbook.xlsx"


def build_demo(out: str | Path = DEMO_FILE) -> dict[str, int]:
    """The public demo workbook: made-up sample data only, a fixed date, and no seller details."""
    records, scope = load_records(SAMPLE_FILE)
    return write_workbook(dedupe(records), out, scope, today=DEMO_DATE, profile={},
                          title_note="Demo built from made-up sample data. Every name, number and address is invented.")


# --------------------------------------------------------------------------
# Workbook

def sheet_title(name: str, used: set[str]) -> str:
    """A legal, unique sheet title. Excel compares titles case-insensitively and caps them at 31 characters."""
    clean = re.sub(r"[\[\]:*?/\\]", "-", name).strip().strip("'") or "Sheet"
    if clean.casefold() in RESERVED_SHEETS:
        clean = f"{clean} (country)"
    title, n = clean[:31], 2
    while title.casefold() in used:
        suffix = f" ({n})"
        title, n = clean[:31 - len(suffix)] + suffix, n + 1
    used.add(title.casefold())
    return title


def cell_value(v):
    if isinstance(v, list):
        return "; ".join(str(x) for x in v)
    return v if v is not None else ""


def set_text(cell, value) -> None:
    """Write a value so that Excel can never treat it as a formula."""
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"
        if value.startswith(FORMULA_PREFIXES):
            cell.quotePrefix = True


def review_line(scope: dict) -> str:
    method = (scope or {}).get("review_method")
    if method == "separate agent":
        return "Separate head-reviewer agent, working from a copy without the finder's notes."
    if method == "self-review":
        return ("Self-review: the same agent re-checked its own work because no separate agent was available. "
                "This is weaker than a separate review; spot-check before relying on it.")
    return "Not stated. Treat the verification labels with extra care."


def write_workbook(records: list[dict], out: str | Path, scope: dict | None = None, title_note: str = "",
                   followups: dict[str, dict[str, object]] | None = None,
                   today: dt.date | None = None, profile: dict | None = None,
                   updates: list[dict] | None = None) -> dict[str, int]:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    scope = scope or {}
    followups = followups or {}
    today = today or dt.date.today()
    ctx = link_context(records)
    labels = dict(FOLLOWUP_COLUMNS)
    affected = apply_standard_updates(records, updates, today=today) if updates is not None else {}
    profile = load_seller_profile() if profile is None else profile

    def derived(key: str, r: dict):
        if key == "_renewal":
            return renewal_text(r, today)
        if key == "_trigger":
            return trigger_text(r)
        if key == "_change":
            return r.get("_change", "")
        if key == "_expiry_flag":
            return expiry_flag(r, today)
        if key == "_brand_links":
            return brand_links(r, ctx)
        if key == "_linked_factories":
            return "; ".join(ctx["factories_by_brand"].get(fold(r["company"]), []))
        if key == "_score":
            return lead_score(r, today)[0]
        if key == "_score_why":
            return lead_score(r, today)[1]
        if key == "_cross_sell":
            return cross_sell(r)
        if key == "_combined":
            return combined_audit_flag(r)
        if key == "_std_change":
            return standard_change_text(r)
        if key == "_hub":
            return hub_of(r)
        if key in ("_fu_day5", "_fu_day12", "_fu_dates"):
            status = str(followups.get(name_key(r), {}).get("Status") or "").strip().casefold()
            if status in FOLLOWUPS_STOP:
                return "Stopped: the lead has replied, decided or opted out."
            if key == "_fu_dates":
                return followup_dates(followups.get(name_key(r), {}).get("Last contact"))
            return followup_day5(r, today, profile) if key == "_fu_day5" else followup_day12(r, profile)
        if key == "_whatsapp":
            status = str(followups.get(name_key(r), {}).get("Status") or "").casefold()
            return "" if status == "do not contact" else whatsapp_draft(r, today, profile)
        if key == "_draft":
            status = str(followups.get(name_key(r), {}).get("Status") or "").casefold()
            return ("No draft: marked Do not contact." if status == "do not contact"
                    else outreach_draft(r, ctx, today, profile))
        if key.startswith("_fu_"):
            return followups.get(name_key(r), {}).get(labels[key], "")
        return r.get(key)

    wb = Workbook()
    about = wb.active
    about.title = "About this file"

    # Group by kind and case-folded country, so "India" and "india" share one sheet.
    grouped: dict[tuple[str, str], list[dict]] = {}
    shown: dict[tuple[str, str], str] = {}
    for r in records:
        key = (r["kind"], fold(r["country"]))
        grouped.setdefault(key, []).append(r)
        shown.setdefault(key, str(r["country"]).strip())
    used = set(RESERVED_SHEETS)
    groups: dict[str, list[dict]] = {}
    brand_sheets: set[str] = set()
    for key in sorted(grouped, key=lambda k: (k[0] == "brand", k[1])):
        label = shown[key] if key[0] == "factory" else f"Brands - {shown[key]}"
        title = sheet_title(label, used)
        groups[title] = grouped[key]
        if key[0] == "brand":
            brand_sheets.add(title)

    order = list(groups)
    counts: dict[str, int] = {}
    header_fill = PatternFill("solid", fgColor="1F3A5F")

    # Call list: the best leads not already in the user's pipeline.
    def in_pipeline(r: dict) -> bool:
        return str(followups.get(name_key(r), {}).get("Status") or "").strip().casefold() in IN_PIPELINE

    callable_ = [r for r in records if r.get("verification_status") != "Could not confirm" and not in_pipeline(r)
                 and (r.get("phones") or r.get("emails") or r.get("contact_page"))]
    top = sorted(callable_, key=lambda r: (-lead_score(r, today)[0], r["company"].lower()))[:CALL_LIST_SIZE]
    call = wb.create_sheet("Call list")
    call_cols = ["Rank", "Company", "Type", "Country", "City", "Hub / travel cluster", "Lead score", "Why now",
                 "Scope (as published)",
                 "Workers (as published)", "Products (as published)", "Best contact (as published)",
                 "Outreach draft (edit, then send it yourself)", "WhatsApp draft (edit, then send it yourself)"]
    call.append(call_cols)
    for c in call[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for i, r in enumerate(top, start=2):
        values = [i - 1, r["company"], r.get("buyer_type") or r["kind"], r["country"], r.get("city"), hub_of(r),
                  lead_score(r, today)[0], why_now(r, today), "; ".join(r.get("standards") or []),
                  r.get("worker_count"), r.get("product_type"), best_contact(r),
                  outreach_draft(r, ctx, today, profile), whatsapp_draft(r, today, profile)]
        for j, v in enumerate(values, start=1):
            set_text(call.cell(row=i, column=j), cell_value(v))
    for j, width in enumerate((6, 28, 12, 14, 16, 18, 10, 50, 26, 14, 20, 32, 60, 45), start=1):
        call.column_dimensions[get_column_letter(j)].width = width
    for row in call.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    call.freeze_panes = "C2"

    # Trips: the best leads grouped by hub or city, so one auditor trip covers several factories.
    pool = sorted(callable_, key=lambda r: (-lead_score(r, today)[0], r["company"].lower()))[:TRIP_POOL_SIZE]
    trips = wb.create_sheet("Trips")
    trips.append(["Hub / travel cluster", "Country", "Leads", "Top score", "Companies (score)"])
    for c in trips[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
    for i, g in enumerate(trip_clusters(pool, today), start=2):
        for j, v in enumerate((g["hub"], g["country"], g["count"], g["top"], g["companies"]), start=1):
            set_text(trips.cell(row=i, column=j), v)
    for j, width in enumerate((24, 14, 8, 10, 90), start=1):
        trips.column_dimensions[get_column_letter(j)].width = width

    # Market updates: every scheme change the scout recorded, and whether the drafts may use it.
    if updates is not None:
        sources = load_standards_sources()
        mk = wb.create_sheet("Market updates")
        mk.append(["Scheme", "Owner", "Change", "Status", "Starts", "Published on", "Leads affected",
                   "Used in drafts", "Evidence (quote)", "Source (owner's own site)", "Checked on", "Reviewer notes"])
        for c in mk[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
        for i, u in enumerate(updates, start=2):
            errs, _ = validate_standard_update(u, sources, today)
            if u.get("status") == "Confirmed" and not errs:
                used = "Yes"
            elif errs:
                used = "No: " + errs[0].split(": ", 1)[-1]
            else:
                used = f"No: {u.get('status') or 'not reviewed'}"
            owner = sources.get(u.get("scheme"), {}).get("owner", "")
            values = (u.get("scheme"), owner, u.get("change"), u.get("status") or "Not reviewed",
                      u.get("effective_date") or "not announced", u.get("published_on"), affected.get(id(u), 0),
                      used, u.get("evidence"), u.get("source_url"), u.get("checked_on"), u.get("reviewer_notes"))
            for j, v in enumerate(values, start=1):
                set_text(mk.cell(row=i, column=j), cell_value(v))
        for j, width in enumerate((14, 22, 50, 18, 14, 14, 10, 30, 45, 50, 12, 40), start=1):
            mk.column_dimensions[get_column_letter(j)].width = width
        for row in mk.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for name in order:
        rows = sorted(groups[name], key=lambda r: (-lead_score(r, today)[0], r["company"].lower()))
        cols = BRAND_COLUMNS if name in brand_sheets else FACTORY_COLUMNS
        ws = wb.create_sheet(name)
        ws.append([label for _, label in cols])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for i, r in enumerate(rows, start=2):
            for j, (key, _) in enumerate(cols, start=1):
                set_text(ws.cell(row=i, column=j), cell_value(derived(key, r)))
        for i, (key, _) in enumerate(cols, start=1):
            width = 60 if key == "_draft" else 45 if key in ("claim_evidence", "requirements", "notes", "_score_why") else 24
            ws.column_dimensions[get_column_letter(i)].width = width
        status_fill = {
            "Verified": "C6EFCE", "Partly verified": "FFEB9C",
            "Claim only": "DDEBF7", "Could not confirm": "FFC7CE",
        }
        for row in ws.iter_rows(min_row=2):
            if row[1].value in status_fill:
                row[1].fill = PatternFill("solid", fgColor=status_fill[row[1].value])
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, str) and is_url(c.value):
                    c.hyperlink = c.value
                    c.font = Font(color="0563C1", underline="single")
        status_col = [k for k, _ in cols].index("_fu_status") + 1
        dv = DataValidation(type="list", formula1='"' + ",".join(FOLLOWUP_STATUSES) + '"', allow_blank=True)
        letter = get_column_letter(status_col)
        dv.add(f"{letter}2:{letter}{len(rows) + 500}")
        ws.add_data_validation(dv)
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = ws.dimensions
        counts[name] = len(rows)

    src = wb.create_sheet("Sources")
    src.append(["URL", "Used for", "Company", "Date seen"])
    for c in src[1]:
        c.font = Font(bold=True)
    seen = set()
    row = 2
    for r in records:
        for key, use, when in (
            ("claim_source_url", "claim", "date_seen"),
            ("contact_source_url", "contact", "date_seen"),
            ("contact_page", "supplier contact page", "date_seen"),
            ("website", "company website", "date_seen"),
            ("verification_source_url", "head reviewer's check", "verified_on"),
            ("cert_expiry_source_url", "certificate expiry", "date_seen"),
            ("listed_by_buyers_source_url", "buyer link", "date_seen"),
            ("trigger_source_url", "buying trigger", "trigger_date"),
            ("iso_certification_body_source_url", "ISO certification body", "date_seen"),
        ):
            u = r.get(key)
            if u and (u, use, r["company"]) not in seen:
                seen.add((u, use, r["company"]))
                for j, v in enumerate((u, use, r["company"], r.get(when) or r.get("date_seen", "")), start=1):
                    set_text(src.cell(row=row, column=j), v)
                row += 1
    src.column_dimensions["A"].width = 70
    src.column_dimensions["C"].width = 35

    lines = [
        ("salesman lead workbook", ""),
        ("Built", today.isoformat()),
        ("Note", title_note),
        ("Countries", ", ".join(scope.get("countries", [])) if scope.get("countries") else ""),
        ("Standards searched", ", ".join(scope.get("standards", [])) if scope.get("standards") else ""),
        ("Sectors", ", ".join(scope.get("sectors", [])) if scope.get("sectors") else ""),
        ("", ""),
        ("Call list", f"The top {CALL_LIST_SIZE} leads by score that you have not pitched, won or opted out, with "
                      "one line on why now. 'Why now' is an estimate from public dates, not a fact."),
        ("Trips", f"The best {TRIP_POOL_SIZE} leads grouped by industrial hub or city (config/hubs.json), so one "
                  "auditor trip can cover several factories."),
        ("Follow-ups", "Day 5 email and day 12 WhatsApp drafts, to send only if there has been no reply. They stop "
                       "once Status is Replied, Meeting booked, Quoted, Won, Lost or Do not contact. Fill in "
                       "'Last contact' to see the dates."),
        ("Combined-audit break-up", "Claims amfori BSCI and another social scheme: amfori has run single-scheme "
                                    "audits only since 1 December 2025 (config/market_rules.json)."),
        ("Market updates", "New scheme versions and rule changes from each owner's own site "
                           "(config/standards_sources.json). Drafts use a change only when the head reviewer "
                           "confirmed it with the owner's own start date; anything else is listed, not pitched."),
        ("ISO certification body", "Only from a public certificate record. SMETA and SLCP auditors are not "
                                   "public, so they are never recorded."),
        ("Rows per sheet", ""),
        *[(n, counts[n]) for n in order],
        ("", ""),
        ("Head review", review_line(scope)),
        ("Verification status", "Set by the head reviewer, who re-opened every source."),
        *[(st, sum(1 for r in records if r.get("verification_status") == st)) for st in VERIFICATION_STATUSES],
        ("Verified", "Claim page is live, an independent public source confirms the standard "
                     "(for ISO, an accredited register such as IAF CertSearch), and every contact is on its cited page."),
        ("Partly verified", "Some of the record is confirmed by an independent source; the reviewer notes say what is not."),
        ("Claim only", "The company's own claim is live and its contacts check out, but no independent public "
                       "source exists. Common for SMETA and SLCP, which publish no public lists."),
        ("Could not confirm", "The claim page is gone, a contact is not on its cited page, or sources conflict. "
                              "Check before using."),
        ("", ""),
        ("How to read it", "Each row is what a company publicly says about itself, where it said it, and when it was seen. "
                            "A claimed standard is not proof of a valid certificate or audit."),
        ("Contacts", "Only contact details the company published for business contact are included. "
                     "Delete any row on request and honour every opt-out."),
        ("Outreach", "Contact companies one at a time, personally. Do not bulk-mail. "
                     "Follow the direct-marketing and data-protection rules that apply to you and to them."),
        ("Sharing", "This file holds personal data. Do not publish it or commit it to a repository."),
        ("", ""),
        ("Expiry priority", "From a certificate expiry date on a public register: Hot = expires in 3 to 6 months, "
                            "the usual window to book the next audit."),
        ("Brand links", "Brands a factory supplies, from a brand's published supplier list or Open Supply Hub, "
                        "and what those brands require, when the brand is in this file."),
        ("Lead score", "0 to 100, rows sorted highest first: verification (Verified 40, Partly 30, Claim only 20), "
                       "renewal window (due 25, coming up 20, current 10, lapsed 5, no date 5), expiry (Hot 30, "
                       "Soon 20, Expired 10), cross-sell 10, a buying trigger in the last 120 days 15, a confirmed scheme "
                       "change starting within a year or in the last 180 days 10, minus 10 "
                       "if seen over a year ago. Could not confirm scores 0."),
        ("Renewal window", "From the published date and the scheme's usual cycle in config/renewal_cycles.json "
                           "(for a yearly scheme, due = 12 to 23 months). Typical cycles, not scheme rules."),
        ("Cross-sell", "Holds ISO 9001 or WRAP, or is a Sedex member, but publishes no SMETA or SLCP audit."),
        ("Sedex member", "Membership of the Sedex platform. It is not an audit."),
        ("Buying trigger", "A recent public sign of audit demand: newly listed by a buyer, a compliance job on the "
                           "company's own careers page, or a buyer mandate in the buyer's own policy."),
        ("Outreach drafts", "Starting points only. Fill in the [brackets], check every fact, and send each one "
                            "yourself, one at a time. This file never sends anything."),
        ("Follow-up columns", "Owner, Status, Last contact, Next step and Next follow-up are yours to fill in. "
                              "Rebuild with --keep-followups to carry them into a new workbook."),
    ]
    for i, (k, v) in enumerate(lines, start=1):
        set_text(about.cell(row=i, column=1), k)
        set_text(about.cell(row=i, column=2), v)
    about["A1"].font = Font(bold=True, size=14)
    about.column_dimensions["A"].width = 24
    about.column_dimensions["B"].width = 100
    for row in about.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    Path(out).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return counts


def read_previous_keys(path: str | Path) -> set[str]:
    from openpyxl import load_workbook

    if not Path(path).exists():
        raise InputError(f"{path}: previous workbook not found")
    keys: set[str] = set()
    for kind, row in iter_lead_rows(load_workbook(path, read_only=True)):
        keys |= record_keys(lead_from_row(kind, row))
    return keys


def new_only(records: list[dict], previous_keys: set[str]) -> list[dict]:
    return [r for r in dedupe(records) if not (record_keys(r) & previous_keys)]


def read_previous(path: str | Path) -> dict[str, dict]:
    """Key -> what the earlier workbook showed (renewal, expiry, status) for each lead."""
    from openpyxl import load_workbook

    if not Path(path).exists():
        raise InputError(f"{path}: previous workbook not found")
    info: dict[str, dict] = {}
    for kind, row in iter_lead_rows(load_workbook(path, read_only=True)):
        shown = {"renewal": str(row.get("Renewal window") or ""), "expiry": str(row.get("Expiry priority") or ""),
                 "status": str(row.get("Status") or ""),
                 "buyers": {fold(b) for b in str(row.get("Listed by buyers (published)") or "").split(";") if b.strip()}}
        for k in record_keys(lead_from_row(kind, row)):
            info[k] = shown
    return info


def diff_rows(records: list[dict], previous: dict[str, dict], today: dt.date | None = None,
              only_signals: bool = False) -> list[dict]:
    """New leads, plus known leads with a new reason to call: a renewal newly due, a certificate newly
    3 to 6 months from expiry, or a new buyer listing.

    Leads already in the user's pipeline (pitched, contacted, quoted, won and so on) or marked
    "Do not contact" are never brought back. With only_signals, brand-new leads are left out too,
    unless a buyer has newly listed them.
    """
    today = today or dt.date.today()
    out = []
    for r in dedupe(records):
        seen = next((previous[k] for k in record_keys(r) if k in previous), None)
        if seen is None:
            if not only_signals:
                out.append({**r, "_change": "New lead"})
            elif r.get("trigger_type") == "new supplier listing" and trigger_is_fresh(r, today):
                out.append({**r, "_change": f"New buyer listing: {'; '.join(r.get('listed_by_buyers') or [])}"})
            continue
        if seen["status"].strip().casefold() in IN_PIPELINE:
            continue
        new_buyers = [b for b in r.get("listed_by_buyers") or [] if fold(b) not in seen.get("buyers", set())]
        windows = renewal_windows(r, today)
        if new_buyers:
            out.append({**r, "_change": f"New buyer listing: {'; '.join(new_buyers)}"})
        elif windows and windows[0][1] == "due" and "renewal due" not in seen["renewal"]:
            out.append({**r, "_change": "Renewal newly due"})
        elif expiry_flag(r, today).startswith("Hot") and not seen["expiry"].startswith("Hot"):
            out.append({**r, "_change": "Certificate expiry newly 3 to 6 months away"})
    return out


def recheck_rows(records: list[dict], today: dt.date | None = None) -> list[dict]:
    """Leads to look at again: renewal due, coming up or lapsed, certificate expiry soon or past, or seen long ago."""
    today = today or dt.date.today()
    out = []
    for r in dedupe(records):
        reasons = []
        windows = renewal_windows(r, today)
        if windows and windows[0][1] != "current":
            reasons.append(f"{windows[0][0]} renewal {windows[0][1]}")
        if expiry_flag(r, today):
            reasons.append("certificate " + expiry_flag(r, today).split(":")[0].lower())
        try:
            if (today - dt.date.fromisoformat(str(r.get("date_seen")))).days > 365:
                reasons.append("seen over a year ago")
        except ValueError:
            pass
        if reasons:
            out.append({**r, "_change": "Recheck: " + "; ".join(reasons)})
    return out


# --------------------------------------------------------------------------
# Buying triggers: new supplier listings

NAME_HEADERS = ("facility name", "factory name", "supplier name", "name", "facility", "factory", "supplier")


def read_supplier_list(path: str | Path) -> list[dict]:
    """Read a saved copy of a buyer's published supplier list (CSV, XLSX or one name per line)."""
    import csv

    path = Path(path)
    if not path.exists():
        raise InputError(f"{path}: supplier list not found")
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        rows = [list(r) for r in load_workbook(path, read_only=True, data_only=True).active.iter_rows(values_only=True)]
    elif path.suffix.lower() in (".csv", ".tsv"):
        text = path.read_text(encoding="utf-8-sig", errors="replace")
        rows = list(csv.reader(text.splitlines(), delimiter="\t" if path.suffix.lower() == ".tsv" else ","))
    else:
        return [{"company": line.strip(), "country": ""} for line in
                path.read_text(encoding="utf-8-sig", errors="replace").splitlines() if line.strip()]
    if not rows:
        return []
    header = [fold(h) for h in rows[0]]
    name_col = next((header.index(h) for h in NAME_HEADERS if h in header), None)
    if name_col is None:
        raise InputError(f"{path}: no facility or supplier name column found (looked for: {', '.join(NAME_HEADERS)})")
    country_col = header.index("country") if "country" in header else None
    out = []
    for row in rows[1:]:
        if name_col < len(row) and row[name_col]:
            country = row[country_col] if country_col is not None and country_col < len(row) else ""
            out.append({"company": str(row[name_col]).strip(), "country": str(country or "").strip()})
    return out


def new_supplier_candidates(old: list[dict], new: list[dict], buyer: str, source_url: str,
                            seen_on: str) -> list[dict]:
    """Facilities on the new copy of a buyer's list that were not on the old copy."""
    before = {(company_key(r["company"]), fold(r["country"])) for r in old}
    out = []
    for r in new:
        key = (company_key(r["company"]), fold(r["country"]))
        if key not in before:
            before.add(key)
            out.append({
                "kind": "factory", "company": r["company"], "country": r["country"],
                "listed_by_buyers": [buyer], "listed_by_buyers_source_url": source_url,
                "trigger_type": "new supplier listing", "trigger_detail": f"newly listed by {buyer}",
                "trigger_source_url": source_url, "trigger_date": seen_on,
            })
    return out


# --------------------------------------------------------------------------
# Checkpoints: a JSONL log so long runs can stop and resume

def checkpoint_append(log: str | Path, entry: dict) -> None:
    Path(log).parent.mkdir(parents=True, exist_ok=True)
    with open(log, "a", encoding="utf-8") as fh:
        fh.write(json.dumps({"at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"), **entry},
                            ensure_ascii=False) + "\n")


def checkpoint_read(log: str | Path) -> tuple[list[dict], list[str], int]:
    """Records (later entries for the same company replace earlier ones), queries done, bad lines skipped."""
    if not Path(log).exists():
        return [], [], 0
    records: dict[str, dict] = {}
    queries: list[str] = []
    bad = 0
    for line in Path(log).read_text(encoding="utf-8").splitlines():
        if not line.strip():
            continue
        try:
            entry = json.loads(line)
        except json.JSONDecodeError:
            bad += 1
            continue
        if entry.get("type") == "record" and isinstance(entry.get("record"), dict):
            rec = entry["record"]
            records[name_key(normalise(rec))] = rec
        elif entry.get("type") == "query" and isinstance(entry.get("query"), str):
            if entry["query"] not in queries:
                queries.append(entry["query"])
        else:
            bad += 1
    return list(records.values()), queries, bad


# --------------------------------------------------------------------------
# Contact check

class _TextExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts: list[str] = []

    def handle_data(self, data):
        self.parts.append(data)

    def handle_starttag(self, tag, attrs):
        for k, v in attrs:
            if k == "href" and v and v.lower().startswith(("mailto:", "tel:")):
                self.parts.append(" " + urllib.parse.unquote(v.split(":", 1)[1]) + " ")


def page_text(html: str) -> str:
    p = _TextExtractor()
    p.feed(html)
    return " ".join(p.parts)


def digits(s: str) -> str:
    return re.sub(r"\D", "", s)


def contact_found(text: str, phones: list[str], emails: list[str]) -> dict[str, bool]:
    """Which of the given phones and emails appear in the page text.

    Emails match case-insensitively, also when written as "name [at] domain".
    Phones match on their last 8 digits, so spacing and country codes don't matter.
    """
    low = text.lower()
    low_alt = re.sub(r"\s*[\[(]\s*at\s*[\])]\s*", "@", low)
    low_alt = re.sub(r"\s*[\[(]\s*dot\s*[\])]\s*", ".", low_alt)
    out: dict[str, bool] = {}
    for e in emails:
        # The address must stand alone: not part of a longer local part or a longer domain.
        pat = re.compile(r"(?<![\w.+-])" + re.escape(e.lower()) + r"(?![\w-]|\.[a-z0-9])")
        out[e] = bool(pat.search(low) or pat.search(low_alt))
    numbers = {digits(t).lstrip("0") for t in PHONE_TOKEN_RE.findall(text)}
    for ph in phones:
        out[ph] = phone_matches(digits(ph).lstrip("0"), numbers)
    return out


PHONE_TOKEN_RE = re.compile(r"\+?\d[\d ().\-]{4,}\d")


def phone_matches(target: str, numbers: set[str]) -> bool:
    """One number on the page must equal the target, or one end the other with at least 8 digits in common."""
    if len(target) < 6:
        return False
    for n in numbers:
        if n == target:
            return True
        short, long_ = sorted((n, target), key=len)
        if len(short) >= 8 and long_.endswith(short):
            return True
    return False


class UnsafeURL(ValueError):
    pass


def _resolve(host: str) -> list[str]:
    return [info[4][0] for info in socket.getaddrinfo(host, None)]


def check_url_safe(url: str, blocked: set[str] | None = None, resolver=_resolve) -> None:
    """Refuse anything but a public http(s) page that is not on the blocked list.

    Stops file:// and other schemes, odd ports, loopback, private, link-local and other
    non-public addresses (also when a name resolves to one), and blocked domains.
    A name could still resolve differently between this check and the request (DNS
    rebinding); run check-contacts only on URLs you collected yourself.
    """
    parts = urllib.parse.urlsplit(url)
    if parts.scheme not in ("http", "https"):
        raise UnsafeURL(f"only http and https pages are read, not '{parts.scheme or 'no scheme'}'")
    host = parts.hostname
    if not host:
        raise UnsafeURL("no host in URL")
    if parts.username or parts.password:
        raise UnsafeURL("URLs with a user name or password are not read")
    try:
        port = parts.port
    except ValueError:
        raise UnsafeURL("bad port")
    if port not in (None, 80, 443):
        raise UnsafeURL(f"port {port} is not read")
    if blocked and is_blocked(url, blocked):
        raise UnsafeURL(f"{host_of(url)} is on the blocked-domain list")
    try:
        addrs = [ipaddress.ip_address(host)]
    except ValueError:
        try:
            addrs = [ipaddress.ip_address(a.split("%", 1)[0]) for a in resolver(host)]
        except OSError as exc:
            raise UnsafeURL(f"could not resolve {host} ({exc})")
    if not addrs or not all(a.is_global for a in addrs):
        raise UnsafeURL(f"{host} is not a public internet address")


class _SafeRedirects(urllib.request.HTTPRedirectHandler):
    def __init__(self, blocked):
        self.blocked = blocked

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        check_url_safe(newurl, self.blocked)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def fetch(url: str, timeout: int = 20, blocked: set[str] | None = None) -> str:
    """Read one public page, re-checking every redirect. Reads at most 2 MB."""
    blocked = load_blocked_domains() if blocked is None else blocked
    check_url_safe(url, blocked)
    opener = urllib.request.build_opener(_SafeRedirects(blocked))
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with opener.open(req, timeout=timeout) as resp:
        charset = resp.headers.get_content_charset() or "utf-8"
        return resp.read(2_000_000).decode(charset, errors="replace")


def check_contacts(records: list[dict], sleep: float = 3.0, fetcher=fetch, robots=None,
                   blocked: set[str] | None = None, resolver=_resolve) -> list[str]:
    """Set contact_check on each record by reading its contact_source_url once."""
    log: list[str] = []
    blocked = load_blocked_domains() if blocked is None else blocked
    robots = robots or (lambda u: robots_allowed(u))
    cache: dict[str, str | None] = {}
    for rec in records:
        r = normalise(rec)
        url = r.get("contact_source_url")
        if not (r["phones"] or r["emails"]) or not url:
            continue
        if url not in cache:
            try:
                check_url_safe(url, blocked, resolver)
            except UnsafeURL as exc:
                cache[url] = None
                log.append(f"{r['company']}: refused {url} ({exc}); not checked")
                rec["contact_check"] = "not checked"
                continue
            try:
                if not robots(url):
                    cache[url] = None
                    log.append(f"{r['company']}: robots.txt disallows {url}; not checked")
                else:
                    cache[url] = page_text(fetcher(url))
                    time.sleep(sleep)
            except Exception as exc:
                cache[url] = None
                log.append(f"{r['company']}: could not read {url} ({exc}); not checked")
        text = cache[url]
        if text is None:
            rec["contact_check"] = "not checked"
            continue
        found = contact_found(text, r["phones"], r["emails"])
        missing = [k for k, ok in found.items() if not ok]
        rec["contact_check"] = "not found" if missing else "found on page"
        log.append(f"{r['company']}: " + ("all contacts found" if not missing else "not on page: " + ", ".join(missing)))
    return log


# --------------------------------------------------------------------------
# Email domain check: DNS only. No connection to any mail server, no test message.

def _mx_lookup(domain: str) -> str:
    """'mail server found', 'no mail server found' or 'domain not found'. Needs dnspython."""
    try:
        import dns.resolver
    except ImportError:
        raise InputError("check-emails needs dnspython: python3 -m pip install -r requirements.txt")
    try:
        dns.resolver.resolve(domain, "MX", lifetime=10)
        return "mail server found"
    except dns.resolver.NXDOMAIN:
        return "domain not found"
    except (dns.resolver.NoAnswer, dns.resolver.NoNameservers):
        try:  # with no MX record, mail can still go to the domain's own address (RFC 5321)
            dns.resolver.resolve(domain, "A", lifetime=10)
            return "mail server found"
        except Exception:
            return "no mail server found"


def check_emails(records: list[dict], lookup=_mx_lookup) -> list[str]:
    """Set email_check on each record from its first email's domain. Sends nothing."""
    log, cache = [], {}
    for rec in records:
        emails = as_list(rec.get("emails"))
        if not emails:
            continue
        bad = [e for e in emails if not EMAIL_RE.match(e)]
        if bad:
            rec["email_check"] = "not checked"
            log.append(f"{rec.get('company')}: not a valid address: {', '.join(bad)}")
            continue
        results = []
        for e in emails:
            domain = e.rsplit("@", 1)[1].lower()
            if domain in FREE_MAIL_DOMAINS:
                results.append("free-mail provider")
                continue
            if domain not in cache:
                try:
                    cache[domain] = lookup(domain)
                except InputError:
                    raise
                except Exception as exc:
                    cache[domain] = "not checked"
                    log.append(f"{rec.get('company')}: could not look up {domain} ({exc})")
            results.append(cache[domain])
        order = ("domain not found", "no mail server found", "not checked", "free-mail provider", "mail server found")
        rec["email_check"] = min(results, key=order.index)
        log.append(f"{rec.get('company')}: {rec['email_check']}")
    return log


# --------------------------------------------------------------------------
# robots.txt

def robots_allowed(url: str, user_agent: str = USER_AGENT, robots_txt: str | None = None,
                   timeout: int = 20, blocked: set[str] | None = None) -> bool:
    """True if robots.txt allows user_agent to fetch url.

    Pass robots_txt to check offline. Otherwise robots.txt is read once, with a timeout,
    through the same safety checks as check-contacts. As robotparser does, 401 or 403
    means "disallow all" and any other 4xx means "no rules".
    """
    parts = urllib.parse.urlsplit(url)
    rp = urllib.robotparser.RobotFileParser()
    if robots_txt is None:
        try:
            robots_txt = fetch(f"{parts.scheme}://{parts.netloc}/robots.txt", timeout=timeout, blocked=blocked)
        except urllib.error.HTTPError as exc:
            if exc.code in (401, 403):
                return False
            if 400 <= exc.code < 500:
                return True
            raise
    rp.parse(robots_txt.splitlines())
    return rp.can_fetch(user_agent, url)


# --------------------------------------------------------------------------
# CLI

def _print_findings(errors: list[str], warnings: list[str]) -> None:
    for w in warnings:
        print(f"warning: {w}")
    for e in errors:
        print(f"error: {e}", file=sys.stderr)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="salesman", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)

    v = sub.add_parser("validate", help="check records against the rules")
    v.add_argument("records")
    v.add_argument("--before-review", action="store_true",
                   help="skip the head-reviewer rules (for the finder's own check)")

    dd = sub.add_parser("dedupe", help="merge duplicates and write the head reviewer's copy, without finder notes")
    dd.add_argument("records")
    dd.add_argument("-o", "--out", required=True)
    dd.add_argument("--notes-out", help="where to keep the finder's notes (default: <out>.finder-notes.json)")

    b = sub.add_parser("build", help="write the lead workbook")
    b.add_argument("records")
    b.add_argument("-o", "--out", required=True)
    b.add_argument("--finder-notes", help="finder notes from dedupe, added back to the Notes column")
    b.add_argument("--keep-followups", help="earlier workbook whose Owner, Status and follow-up columns to keep")

    d = sub.add_parser("diff", help="write only records not in an earlier workbook")
    d.add_argument("records")
    d.add_argument("--previous", required=True)
    d.add_argument("-o", "--out", required=True)
    d.add_argument("--finder-notes", help="finder notes from dedupe, added back to the Notes column")
    d.add_argument("--keep-followups", help="earlier workbook whose Owner, Status and follow-up columns to keep")
    d.add_argument("--only-signals", action="store_true",
                   help="weekly mode: only renewals newly due, expiries newly hot and new buyer listings")

    ce = sub.add_parser("check-emails", help="check each email's domain has a mail server (no messages are sent)")
    ce.add_argument("records")
    ce.add_argument("-o", "--out", help="write updated records here (default: print only)")

    e = sub.add_parser("export-csv", help="write a workbook's leads to one CSV for your CRM")
    e.add_argument("workbook")
    e.add_argument("-o", "--out", required=True)
    e.add_argument("--include-do-not-contact", action="store_true",
                   help="also write rows whose Status is 'Do not contact' (left out by default)")
    e.add_argument("--preset", choices=CRM_PRESETS, default="generic",
                   help="column layout: generic (every column), hubspot or pipedrive")

    dm = sub.add_parser("demo", help="rebuild examples/demo-workbook.xlsx from the made-up sample")
    dm.add_argument("-o", "--out", default=str(DEMO_FILE))

    ck = sub.add_parser("checklists", help="write a readiness checklist per factory, for schemes with checked notes")
    ck.add_argument("records")
    ck.add_argument("--out-dir", default="leads/checklists")
    ck.add_argument("--updates", help="reviewed scheme changes to add to each checklist (leads/standards-updates.json)")

    sw = sub.add_parser("standards-watch", help="read each scheme owner's news page and list headlines new since the last run")
    sw.add_argument("--state", default="leads/standards-state.json", help="where the last run's headlines are kept")
    sw.add_argument("--sleep", type=float, default=3.0, help="seconds between page reads")
    sw.add_argument("-o", "--out", help="also write the report as JSON")

    sv = sub.add_parser("standards-validate", help="check recorded scheme changes against the rules")
    sv.add_argument("updates")
    sv.add_argument("--before-review", action="store_true", help="allow changes the head reviewer has not checked yet")

    sub.add_parser("standards-queries", help="print web searches limited to each scheme owner's own site")

    rc = sub.add_parser("recheck", help="list leads whose renewal or certificate needs another look")
    rc.add_argument("records")
    rc.add_argument("-o", "--out", help="also write them to a workbook")

    ns = sub.add_parser("new-suppliers", help="facilities newly added to a buyer's published supplier list")
    ns.add_argument("--old", required=True, help="the saved earlier copy of the list")
    ns.add_argument("--new", required=True, help="the saved current copy of the list")
    ns.add_argument("--buyer", required=True)
    ns.add_argument("--source-url", required=True, help="where the buyer publishes the list")
    ns.add_argument("--date", help="date the new copy was saved (default: today)")
    ns.add_argument("-o", "--out", required=True)

    cp = sub.add_parser("checkpoint", help="log progress so a long run can resume")
    cp.add_argument("log", help="the run's JSONL log, for example leads/run.jsonl")
    cp_action = cp.add_mutually_exclusive_group(required=True)
    cp_action.add_argument("--add", help="JSON file with one record or a list of records to log")
    cp_action.add_argument("--query", help="a search query that has been run")
    cp_action.add_argument("--status", action="store_true", help="show what the log holds")
    cp_action.add_argument("--export", help="write the logged records to a JSON file for validate")

    pl = sub.add_parser("pipeline", help="one command: prepare for the head review, or finish after it")
    pl.add_argument("records")
    pl.add_argument("--out-dir", default="leads")
    pl.add_argument("--previous", help="earlier workbook for the new-leads file (default: the last workbook in --out-dir)")
    pl.add_argument("--standards", help="reviewed scheme changes (default: standards-updates.json in --out-dir, if there)")
    pl.add_argument("--only-signals", action="store_true",
                    help="weekly mode: the new-leads file holds only renewals newly due, expiries newly hot and new buyer listings")

    q = sub.add_parser("queries", help="print search queries for an industrial hub, in English and the local language")
    q.add_argument("--hub", help="hub name, for example Tiruppur; leave out to list hubs")
    q.add_argument("--standards", default="SMETA,SLCP,amfori BSCI")

    c = sub.add_parser("check-contacts", help="check each contact appears on its cited page")
    c.add_argument("records")
    c.add_argument("-o", "--out", help="write updated records here (default: print only)")
    c.add_argument("--sleep", type=float, default=3.0, help="seconds between page reads")

    r = sub.add_parser("robots", help="check robots.txt for a URL")
    r.add_argument("url")
    r.add_argument("--user-agent", default=USER_AGENT)

    args = p.parse_args(argv)
    try:
        return _run(args)
    except InputError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1


def run_pipeline(records_path: str, out_dir: str, previous: str | None = None, only_signals: bool = False,
                 standards: str | None = None) -> int:
    """Prepare: check and de-duplicate for the head reviewer. Finish: check, build, diff and export."""
    import shutil

    out = Path(out_dir)
    records, scope = load_records(records_path)
    if any(not r.get("verification_status") for r in records):
        errors, warnings = validate_all(records, require_review=False)
        _print_findings(errors, warnings)
        if errors:
            print(f"{len(errors)} error(s); fix them and run again.", file=sys.stderr)
            return 1
        review = out / "for-review.json"
        rows, notes, removed = split_for_review(dedupe(records))
        write_json(review, {"scope": scope, "records": rows})
        write_json(f"{review}.finder-notes.json", notes)
        print(f"Step 1 of 2 done: {len(rows)} record(s) ready for the head reviewer in {review}.")
        if removed:
            print(f"Removed {removed} verification field(s) the finder had filled in.")
        print("Next: the head reviewer checks each record (SKILL.md section 6), runs")
        print(f"  python3 scripts/salesman.py check-contacts {review} -o {out / 'reviewed.json'}")
        print(f"sets a verification status on every record in {out / 'reviewed.json'}, then runs")
        print(f"  python3 scripts/salesman.py pipeline {out / 'reviewed.json'} --out-dir {out}")
        return 0

    errors, warnings = validate_all(records)
    _print_findings(errors, warnings)
    if errors:
        print(f"{len(errors)} error(s); nothing written.", file=sys.stderr)
        return 1
    rows = dedupe(records)
    notes_file = out / "for-review.json.finder-notes.json"
    if notes_file.exists():
        notes = read_json(notes_file)
        if isinstance(notes, dict):
            rows = attach_notes(rows, notes)
    merged_errors, _ = validate_all(rows)
    if merged_errors:
        _print_findings(merged_errors, [])
        print("Merged duplicates break the rules above; review them again. Nothing written.", file=sys.stderr)
        return 1

    updates = None
    std_path = Path(standards) if standards else out / "standards-updates.json"
    if standards or std_path.exists():
        updates = load_standard_updates(std_path)
        std_errors, std_warnings = validate_standard_updates(updates)
        _print_findings(std_errors, std_warnings)
        if std_errors:
            print(f"{len(std_errors)} error(s) in {std_path}; fix or remove those changes. Nothing written.",
                  file=sys.stderr)
            return 1
        print(f"{len(usable_updates(updates))} confirmed scheme change(s) from {std_path} used in scores and drafts")

    workbook = out / "salesman-leads.xlsx"
    backup = out / "salesman-leads.previous.xlsx"
    followups = {}
    if workbook.exists():
        followups = read_followups(workbook)
        shutil.copyfile(workbook, backup)
        print(f"kept your follow-up columns; the old workbook is saved as {backup}")
    counts = write_workbook(rows, workbook, scope, followups=followups, updates=updates)
    for name, n in counts.items():
        print(f"{name}: {n}")
    print(f"wrote {workbook}")

    prev = Path(previous) if previous else (backup if backup.exists() else None)
    if prev:
        fresh = diff_rows(rows, read_previous(prev), only_signals=only_signals)
        new_book = out / "new-leads.xlsx"
        write_workbook(fresh, new_book, scope, followups=followups, updates=updates,
                       title_note=f"New leads and newly urgent renewals, compared with {prev.name}")
        print(f"wrote {new_book} ({len(fresh)} new or newly urgent)")
    written, skipped = export_csv(workbook, out / "crm.csv")
    print(f"wrote {out / 'crm.csv'} ({written} row(s); {skipped} 'Do not contact' left out)")
    return 0


def write_json(path: str | Path, data) -> None:
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def _run(args) -> int:
    if args.cmd == "robots":
        try:
            check_url_safe(args.url, load_blocked_domains())
            ok = robots_allowed(args.url, args.user_agent)
        except UnsafeURL as exc:
            print(f"refused: {exc}")
            return 2
        except InputError:
            raise
        except Exception as exc:  # network or parse failure
            print(f"unknown: could not read robots.txt ({exc}); read gently or skip")
            return 2
        print("allowed" if ok else "disallowed")
        return 0 if ok else 1

    if args.cmd == "demo":
        counts = build_demo(args.out)
        print(f"wrote {args.out} ({sum(counts.values())} made-up row(s))")
        return 0

    if args.cmd == "checklists":
        records, _ = load_records(args.records)
        updates = load_standard_updates(args.updates) if args.updates else None
        paths = write_checklists(records, args.out_dir, updates=updates)
        for path in paths:
            print(f"wrote {path}")
        print(f"{len(paths)} checklist(s); schemes with checked notes: {', '.join(load_checklists()['schemes'])}")
        return 0

    if args.cmd == "recheck":
        records, scope = load_records(args.records)
        rows = recheck_rows(records)
        for r in rows:
            print(f"{r['company']} ({r['country']}): {r['_change'].removeprefix('Recheck: ')}")
        print(f"{len(rows)} lead(s) to look at again")
        if args.out and rows:
            write_workbook(rows, args.out, scope, title_note="Leads to recheck")
            print(f"wrote {args.out}")
        return 0

    if args.cmd == "new-suppliers":
        seen_on = args.date or dt.date.today().isoformat()
        try:
            dt.date.fromisoformat(seen_on)
        except ValueError:
            raise InputError("--date must be YYYY-MM-DD")
        if not is_url(args.source_url) or is_blocked(args.source_url, load_blocked_domains()):
            raise InputError("--source-url must be an http(s) page that is not on the blocked-domain list")
        found = new_supplier_candidates(read_supplier_list(args.old), read_supplier_list(args.new),
                                        args.buyer, args.source_url, seen_on)
        write_json(args.out, {
            "note": "Leads to research, not finished records. Each still needs its own public claim, sources "
                    "and the head review before it goes in a workbook.",
            "candidates": found,
        })
        print(f"wrote {args.out} ({len(found)} newly listed)")
        return 0

    if args.cmd == "checkpoint":
        if args.add:
            data = read_json(args.add)
            items = data if isinstance(data, list) else [data]
            if not all(isinstance(x, dict) for x in items):
                raise InputError(f"{args.add}: expected a record or a list of records")
            for rec in items:
                checkpoint_append(args.log, {"type": "record", "record": rec})
            print(f"logged {len(items)} record(s)")
        elif args.query:
            checkpoint_append(args.log, {"type": "query", "query": args.query})
            print("logged query")
        else:
            records, queries, bad = checkpoint_read(args.log)
            if args.export:
                write_json(args.export, records)
                print(f"wrote {args.export} ({len(records)} record(s))")
            else:
                by: dict[str, int] = {}
                for r in records:
                    k = f"{r.get('kind', '?')} / {r.get('country', '?')}"
                    by[k] = by.get(k, 0) + 1
                print(f"{len(records)} record(s), {len(queries)} query(ies) done")
                for k, n in sorted(by.items()):
                    print(f"  {k}: {n}")
                for q in queries:
                    print(f"  done: {q}")
            if bad:
                print(f"skipped {bad} unreadable line(s) in {args.log}")
        return 0

    if args.cmd == "pipeline":
        return run_pipeline(args.records, args.out_dir, args.previous, args.only_signals, args.standards)

    if args.cmd == "standards-queries":
        for line in standards_queries():
            print(line)
        return 0

    if args.cmd == "standards-validate":
        updates = load_standard_updates(args.updates)
        errors, warnings = validate_standard_updates(updates, require_review=not args.before_review)
        _print_findings(errors, warnings)
        usable = usable_updates(updates)
        print(f"{len(updates)} change(s): {len(usable)} confirmed and usable in drafts, "
              f"{len(updates) - len(usable)} listed only; {len(errors)} error(s), {len(warnings)} warning(s)")
        return 1 if errors else 0

    if args.cmd == "standards-watch":
        state_path = Path(args.state)
        state = read_json(state_path) if state_path.exists() else {}
        if not isinstance(state, dict):
            raise InputError(f"{state_path}: expected an object")
        new_state, report = standards_watch(state, sleep=args.sleep)
        write_json(state_path, new_state)
        for e in report:
            print(f"{e['scheme']}: {e['url']}: {e['result']}")
            for h in e["new_headlines"]:
                print(f"    new headline (page text, not a fact): {h}")
        if args.out:
            write_json(args.out, {"checked_on": dt.date.today().isoformat(), "pages": report})
            print(f"wrote {args.out}")
        print("Next: the standards scout opens each new headline on the owner's own site and records any "
              "change in leads/standards-updates.json (SKILL.md section 8); the head reviewer confirms it.")
        return 0

    if args.cmd == "export-csv":
        written, skipped = export_csv(args.workbook, args.out, args.include_do_not_contact, args.preset)
        print(f"wrote {args.out} ({written} row(s); {skipped} 'Do not contact' row(s) left out)")
        return 0

    if args.cmd == "queries":
        hubs = load_hubs()
        if not args.hub:
            for h in hubs:
                print(f"{h['name']} ({h['country']}): {', '.join(h['sectors'])}")
            return 0
        for line in hub_queries(args.hub, [x.strip() for x in args.standards.split(",") if x.strip()], hubs):
            print(line)
        return 0

    if args.cmd == "check-emails":
        data = read_json(args.records)
        records, _ = split_records(data)
        for line in check_emails(records):
            print(line)
        if args.out:
            write_json(args.out, data)
            print(f"wrote {args.out}")
        return 0

    if args.cmd == "check-contacts":
        data = read_json(args.records)
        records, _ = split_records(data)
        for line in check_contacts(records, sleep=args.sleep):
            print(line)
        if args.out:
            write_json(args.out, data)
            print(f"wrote {args.out}")
        return 0

    records, scope = load_records(args.records)
    before_review = getattr(args, "before_review", False) or args.cmd == "dedupe"
    if not before_review and scope.get("review_method") not in REVIEW_METHODS:
        print("warning: scope.review_method is not set to 'separate agent' or 'self-review'; "
              "the workbook will say the review method was not stated")
    errors, warnings = validate_all(records, require_review=not before_review)
    _print_findings(errors, warnings)
    if errors:
        print(f"{len(errors)} error(s); nothing written." if args.cmd != "validate" else f"{len(errors)} error(s).",
              file=sys.stderr)
        return 1

    if args.cmd == "validate":
        print(f"ok: {len(records)} record(s), {len(warnings)} warning(s)")
        return 0

    if args.cmd == "dedupe":
        rows, notes, removed = split_for_review(dedupe(records))
        notes_out = args.notes_out or f"{args.out}.finder-notes.json"
        write_json(args.out, {"scope": scope, "records": rows})
        write_json(notes_out, notes)
        print(f"wrote {args.out} ({len(records)} in, {len(rows)} out), finder notes kept apart in {notes_out}")
        if removed:
            print(f"removed {removed} verification field(s) the finder had filled in; only the head reviewer sets them")
        return 0

    if args.cmd == "build":
        rows = dedupe(records)
    else:
        rows = diff_rows(records, read_previous(args.previous), only_signals=args.only_signals)
    if args.finder_notes:
        notes = read_json(args.finder_notes)
        if not isinstance(notes, dict):
            raise InputError(f"{args.finder_notes}: expected the finder-notes file written by dedupe")
        rows = attach_notes(rows, notes)
    merged_errors, _ = validate_all(rows, require_review=True)
    if merged_errors:
        _print_findings(merged_errors, [])
        print("Merged duplicates break the rules above; review them again. Nothing written.", file=sys.stderr)
        return 1
    keep = args.keep_followups or (args.previous if args.cmd == "diff" else None)
    followups = read_followups(keep) if keep else {}
    if args.cmd == "build":
        counts = write_workbook(rows, args.out, scope, followups=followups)
    else:
        counts = write_workbook(rows, args.out, scope, followups=followups,
                                title_note=f"New leads and newly urgent renewals, compared with {Path(args.previous).name}")
    for name, n in counts.items():
        print(f"{name}: {n}")
    print(f"wrote {args.out} ({len(rows)} row(s))")
    return 0


if __name__ == "__main__":
    sys.exit(main())
