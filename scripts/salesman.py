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

# Canonical standard names, with common spellings mapped to them.
ALLOWED_STANDARDS = {
    "smeta": "SMETA",
    "sedex": "SMETA",
    "sedex smeta": "SMETA",
    "smeta 2-pillar": "SMETA",
    "smeta 4-pillar": "SMETA",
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
STALE_AFTER_YEARS = 2  # SMETA and SLCP usually repeat every one to two years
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
RESERVED_SHEETS = {"about this file", "sources"}
TEXT_FIELDS = (
    "kind", "company", "country", "city", "state", "sector", "requirements", "claim_evidence",
    "claim_source_url", "cert_or_audit_date", "contact_person", "contact_role", "website", "contact_page",
    "contact_source_url", "date_seen", "notes", "contact_check", "verification_status",
    "verification_source_url", "verified_on", "verification_notes",
)
LIST_FIELDS = ("standards", "phones", "emails")
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


class InputError(ValueError):
    """A problem with the user's input that should be reported without a traceback."""
USER_AGENT = "salesman-skill (+https://github.com/sachinimrana-ui/salesman)"

FACTORY_COLUMNS = [
    ("company", "Company"),
    ("verification_status", "Verification status"),
    ("country", "Country"),
    ("city", "City"),
    ("state", "State / province"),
    ("sector", "Sector"),
    ("standards", "Standards claimed"),
    ("cert_or_audit_date", "Date published by company"),
    ("_age_flag", "Claim age"),
    ("contact_person", "Contact person (as published)"),
    ("contact_role", "Role"),
    ("phones", "Phone(s)"),
    ("emails", "Email(s)"),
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
]

BRAND_COLUMNS = [
    ("company", "Brand / buyer"),
    ("verification_status", "Verification status"),
    ("country", "Sourcing country"),
    ("sector", "Sector"),
    ("requirements", "What they require of suppliers"),
    ("standards", "Schemes named"),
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
    r["kind"] = str(r.get("kind", "")).lower()
    for key in ("phones", "emails"):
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

    for f in ("claim_source_url", "contact_source_url", "website", "contact_page", "verification_source_url"):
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
            elif is_stale(d, today):
                warnings.append(f"cert_or_audit_date is more than {STALE_AFTER_YEARS} years old; "
                                "the claim may be out of date")

    if require_review:
        errors += verification_errors(r, warnings, today)

    if not r["phones"] and not r["emails"] and not r.get("contact_page"):
        warnings.append("no published contact found")
    return errors, warnings


def is_stale(d: dt.date, today: dt.date) -> bool:
    try:
        cutoff = today.replace(year=today.year - STALE_AFTER_YEARS)
    except ValueError:  # 29 February
        cutoff = today.replace(year=today.year - STALE_AFTER_YEARS, day=28)
    return d < cutoff


def age_flag(r: dict, today: dt.date | None = None) -> str:
    d = parse_partial_date(str(r.get("cert_or_audit_date") or ""))
    if d and is_stale(d, today or dt.date.today()):
        return f"Older than {STALE_AFTER_YEARS} years"
    return ""


def parse_partial_date(v: str) -> dt.date | None:
    """Parse YYYY, YYYY-MM or YYYY-MM-DD into the earliest real date it can mean, or None."""
    if not DATE_RE.match(v):
        return None
    parts = [int(x) for x in v.split("-")] + [1, 1]
    try:
        return dt.date(parts[0], parts[1], parts[2])
    except ValueError:
        return None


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


def write_workbook(records: list[dict], out: str | Path, scope: dict | None = None, title_note: str = "") -> dict[str, int]:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    scope = scope or {}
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
    for name in order:
        rows = sorted(groups[name], key=lambda r: (str(r.get("city") or ""), r["company"].lower()))
        cols = BRAND_COLUMNS if name in brand_sheets else FACTORY_COLUMNS
        ws = wb.create_sheet(name)
        ws.append([label for _, label in cols])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for i, r in enumerate(rows, start=2):
            for j, (key, _) in enumerate(cols, start=1):
                value = age_flag(r) if key == "_age_flag" else r.get(key)
                set_text(ws.cell(row=i, column=j), cell_value(value))
        for i, (key, _) in enumerate(cols, start=1):
            width = 45 if key in ("claim_evidence", "requirements", "notes") else 24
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
        ("Built", dt.date.today().isoformat()),
        ("Note", title_note),
        ("Countries", ", ".join(scope.get("countries", [])) if scope.get("countries") else ""),
        ("Standards searched", ", ".join(scope.get("standards", [])) if scope.get("standards") else ""),
        ("Sectors", ", ".join(scope.get("sectors", [])) if scope.get("sectors") else ""),
        ("", ""),
        ("Rows per sheet", ""),
        *[(n, counts[n]) for n in order],
        ("", ""),
        ("Verification status", "Set by a separate head reviewer who re-opened every source."),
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
    wb = load_workbook(path, read_only=True)
    keys: set[str] = set()
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            continue
        col = {h: i for i, h in enumerate(header)}
        if "Brand / buyer" in col:
            kind, name_col = "brand", col["Brand / buyer"]
            country_col = col.get("Sourcing country")
        elif "Company" in col and "Standards claimed" in col:
            kind, name_col = "factory", col["Company"]
            country_col = col.get("Country")
        else:
            continue  # About and Sources sheets
        fallback_country = ws.title.removeprefix("Brands - ")
        web_col = col.get("Website")
        for row in rows:
            if not row[name_col]:
                continue
            rec = {
                "kind": kind,
                "company": str(row[name_col]),
                "country": str(row[country_col]) if country_col is not None and row[country_col] else fallback_country,
                "website": str(row[web_col]) if web_col is not None and row[web_col] else None,
            }
            keys |= record_keys(rec)
    return keys


def new_only(records: list[dict], previous_keys: set[str]) -> list[dict]:
    return [r for r in dedupe(records) if not (record_keys(r) & previous_keys)]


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
# robots.txt

def robots_allowed(url: str, user_agent: str = USER_AGENT, robots_txt: str | None = None,
                   timeout: int = 20) -> bool:
    """True if robots.txt allows user_agent to fetch url.

    Pass robots_txt to check offline. Otherwise robots.txt is read once, with a timeout,
    through the same safety checks as check-contacts. As robotparser does, 401 or 403
    means "disallow all" and any other 4xx means "no rules".
    """
    parts = urllib.parse.urlsplit(url)
    rp = urllib.robotparser.RobotFileParser()
    if robots_txt is None:
        try:
            robots_txt = fetch(f"{parts.scheme}://{parts.netloc}/robots.txt", timeout=timeout)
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

    d = sub.add_parser("diff", help="write only records not in an earlier workbook")
    d.add_argument("records")
    d.add_argument("--previous", required=True)
    d.add_argument("-o", "--out", required=True)
    d.add_argument("--finder-notes", help="finder notes from dedupe, added back to the Notes column")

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
        rows = new_only(records, read_previous_keys(args.previous))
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
    if args.cmd == "build":
        counts = write_workbook(rows, args.out, scope)
    else:
        counts = write_workbook(rows, args.out, scope,
                                title_note=f"New records only, compared with {Path(args.previous).name}")
    for name, n in counts.items():
        print(f"{name}: {n}")
    print(f"wrote {args.out} ({len(rows)} row(s))")
    return 0


if __name__ == "__main__":
    sys.exit(main())
