#!/usr/bin/env python3
"""salesman: validate, de-duplicate and write public-source lead records.

Subcommands:
  validate <records.json>                     check records against the rules
  build    <records.json> -o <out.xlsx>       write the lead workbook
  diff     <records.json> --previous <old.xlsx> -o <new.xlsx>
                                              write only records not in <old.xlsx>
  robots   <url> [--user-agent UA]            check robots.txt for a URL

The searching itself is done by the agent with its web tools. This script never
fetches pages except robots.txt, and never sends anything anywhere.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import urllib.parse
import urllib.robotparser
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

FACTORY_COLUMNS = [
    ("company", "Company"),
    ("city", "City"),
    ("state", "State / province"),
    ("sector", "Sector"),
    ("standards", "Standards claimed"),
    ("cert_or_audit_date", "Date published by company"),
    ("contact_person", "Contact person (as published)"),
    ("contact_role", "Role"),
    ("phones", "Phone(s)"),
    ("emails", "Email(s)"),
    ("website", "Website"),
    ("claim_evidence", "Evidence (quote)"),
    ("claim_source_url", "Claim source"),
    ("contact_source_url", "Contact source"),
    ("date_seen", "Date seen"),
    ("notes", "Notes"),
]

BRAND_COLUMNS = [
    ("company", "Brand / buyer"),
    ("sector", "Sector"),
    ("requirements", "What they require of suppliers"),
    ("standards", "Schemes named"),
    ("contact_page", "Supplier / sourcing contact page"),
    ("phones", "Phone(s)"),
    ("emails", "Email(s)"),
    ("claim_source_url", "Requirement source"),
    ("contact_source_url", "Contact source"),
    ("date_seen", "Date seen"),
    ("notes", "Notes"),
]


# --------------------------------------------------------------------------
# Loading and normalising

def load_records(path: str | Path) -> tuple[list[dict], dict]:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if isinstance(data, list):
        return data, {}
    if isinstance(data, dict) and isinstance(data.get("records"), list):
        return data["records"], data.get("scope") or {}
    raise ValueError("Input must be a list of records or an object with a 'records' list.")


def load_blocked_domains(path: Path = BLOCKED_DOMAINS_FILE) -> set[str]:
    if not path.exists():
        return set()
    out = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.split("#", 1)[0].strip().lower()
        if line:
            out.add(line)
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


def company_key(name: str) -> str:
    n = name.lower()
    n = re.sub(r"\b(private|pvt|limited|ltd|llp|pt|tbk|inc|co|company|corp|corporation)\b\.?", " ", n)
    return re.sub(r"[^a-z0-9]+", "", n)


def record_keys(r: dict) -> set[str]:
    keys = {f"name:{company_key(r.get('company', ''))}|{str(r.get('country', '')).lower()}|{r.get('kind')}"}
    if r.get("website"):
        keys.add(f"web:{host_of(r['website'])}|{r.get('kind')}")
    return keys


# --------------------------------------------------------------------------
# Validation

def is_url(value: str) -> bool:
    parts = urllib.parse.urlsplit(value or "")
    return parts.scheme in ("http", "https") and bool(parts.hostname)


def validate_record(rec: dict, blocked: set[str], today: dt.date | None = None) -> tuple[list[str], list[str]]:
    today = today or dt.date.today()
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

    for f in ("claim_source_url", "contact_source_url", "website", "contact_page"):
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
        elif not DATE_RE.match(str(v)):
            errors.append("cert_or_audit_date must be YYYY, YYYY-MM or YYYY-MM-DD")
        elif int(str(v)[:4]) < today.year - 3:
            warnings.append("cert_or_audit_date is more than three years old")

    if not r["phones"] and not r["emails"] and not r.get("contact_page"):
        warnings.append("no published contact found")
    return errors, warnings


def validate_all(records: list[dict], blocked: set[str] | None = None, today: dt.date | None = None) -> tuple[list[str], list[str]]:
    blocked = load_blocked_domains() if blocked is None else blocked
    errors, warnings = [], []
    for i, rec in enumerate(records):
        label = f"record {i + 1} ({rec.get('company', '?')})"
        e, w = validate_record(rec, blocked, today)
        errors += [f"{label}: {m}" for m in e]
        warnings += [f"{label}: {m}" for m in w]
    return errors, warnings


# --------------------------------------------------------------------------
# De-duplication

def merge(a: dict, b: dict) -> dict:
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
    return out


def dedupe(records: list[dict]) -> list[dict]:
    result: list[dict] = []
    index: dict[str, int] = {}
    for rec in map(normalise, records):
        keys = record_keys(rec)
        hit = next((index[k] for k in keys if k in index), None)
        if hit is None:
            result.append(rec)
            pos = len(result) - 1
        else:
            result[hit] = merge(result[hit], rec)
            pos = hit
        for k in record_keys(result[pos]):
            index[k] = pos
    return result


# --------------------------------------------------------------------------
# Workbook

def sheet_title(name: str) -> str:
    clean = re.sub(r"[\[\]:*?/\\]", "-", name)
    return clean[:31]


def cell_value(v):
    if isinstance(v, list):
        return "; ".join(v)
    return v if v is not None else ""


def write_workbook(records: list[dict], out: str | Path, scope: dict | None = None, title_note: str = "") -> dict[str, int]:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    scope = scope or {}
    wb = Workbook()
    about = wb.active
    about.title = "About this file"

    groups: dict[str, list[dict]] = {}
    for r in records:
        name = r["country"] if r["kind"] == "factory" else f"Brands - {r['country']}"
        groups.setdefault(sheet_title(name), []).append(r)

    order = sorted(groups, key=lambda n: (n.startswith("Brands - "), n.lower()))
    counts: dict[str, int] = {}
    header_fill = PatternFill("solid", fgColor="1F3A5F")
    for name in order:
        rows = sorted(groups[name], key=lambda r: (str(r.get("city") or ""), r["company"].lower()))
        cols = BRAND_COLUMNS if name.startswith("Brands - ") else FACTORY_COLUMNS
        ws = wb.create_sheet(name)
        ws.append([label for _, label in cols])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append([cell_value(r.get(key)) for key, _ in cols])
        for i, (key, _) in enumerate(cols, start=1):
            width = 45 if key in ("claim_evidence", "requirements", "notes") else 24
            ws.column_dimensions[get_column_letter(i)].width = width
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, str) and c.value.startswith(("http://", "https://")):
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
    for r in records:
        for key, use in (("claim_source_url", "claim"), ("contact_source_url", "contact")):
            u = r.get(key)
            if u and (u, use, r["company"]) not in seen:
                seen.add((u, use, r["company"]))
                src.append([u, use, r["company"], r.get("date_seen", "")])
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
        ("How to read it", "Each row is what a company publicly says about itself, where it said it, and when it was seen. "
                            "A claimed standard is not proof of a valid certificate or audit."),
        ("Contacts", "Only contact details the company published for business contact are included. "
                     "Delete any row on request and honour every opt-out."),
        ("Outreach", "Contact companies one at a time, personally. Do not bulk-mail. "
                     "Follow the direct-marketing and data-protection rules that apply to you and to them."),
        ("Sharing", "This file holds personal data. Do not publish it or commit it to a repository."),
    ]
    for k, v in lines:
        about.append([k, v])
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

    wb = load_workbook(path, read_only=True)
    keys: set[str] = set()
    for ws in wb.worksheets:
        if ws.title in ("About this file", "Sources"):
            continue
        is_brand = ws.title.startswith("Brands - ")
        kind = "brand" if is_brand else "factory"
        country = ws.title.removeprefix("Brands - ")
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            continue
        col = {h: i for i, h in enumerate(header)}
        name_col = col.get("Brand / buyer" if is_brand else "Company")
        web_col = col.get("Website")
        for row in rows:
            if name_col is None or not row[name_col]:
                continue
            keys.add(f"name:{company_key(str(row[name_col]))}|{country.lower()}|{kind}")
            if web_col is not None and row[web_col]:
                keys.add(f"web:{host_of(str(row[web_col]))}|{kind}")
    return keys


def new_only(records: list[dict], previous_keys: set[str]) -> list[dict]:
    return [r for r in dedupe(records) if not (record_keys(r) & previous_keys)]


# --------------------------------------------------------------------------
# robots.txt

def robots_allowed(url: str, user_agent: str = "salesman-skill", robots_txt: str | None = None) -> bool:
    """True if robots.txt allows user_agent to fetch url.

    Pass robots_txt to check offline; otherwise robots.txt is fetched once.
    """
    parts = urllib.parse.urlsplit(url)
    rp = urllib.robotparser.RobotFileParser()
    if robots_txt is None:
        rp.set_url(f"{parts.scheme}://{parts.netloc}/robots.txt")
        rp.read()
    else:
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

    b = sub.add_parser("build", help="write the lead workbook")
    b.add_argument("records")
    b.add_argument("-o", "--out", required=True)

    d = sub.add_parser("diff", help="write only records not in an earlier workbook")
    d.add_argument("records")
    d.add_argument("--previous", required=True)
    d.add_argument("-o", "--out", required=True)

    r = sub.add_parser("robots", help="check robots.txt for a URL")
    r.add_argument("url")
    r.add_argument("--user-agent", default="salesman-skill")

    args = p.parse_args(argv)

    if args.cmd == "robots":
        try:
            ok = robots_allowed(args.url, args.user_agent)
        except Exception as exc:  # network or parse failure
            print(f"unknown: could not read robots.txt ({exc}); read gently or skip")
            return 2
        print("allowed" if ok else "disallowed")
        return 0 if ok else 1

    records, scope = load_records(args.records)
    errors, warnings = validate_all(records)
    _print_findings(errors, warnings)
    if errors:
        print(f"{len(errors)} error(s); nothing written." if args.cmd != "validate" else f"{len(errors)} error(s).", file=sys.stderr)
        return 1

    if args.cmd == "validate":
        print(f"ok: {len(records)} record(s), {len(warnings)} warning(s)")
        return 0

    if args.cmd == "build":
        rows = dedupe(records)
        counts = write_workbook(rows, args.out, scope)
    else:
        prev = read_previous_keys(args.previous)
        rows = new_only(records, prev)
        counts = write_workbook(rows, args.out, scope, title_note=f"New records only, compared with {Path(args.previous).name}")
    for name, n in counts.items():
        print(f"{name}: {n}")
    print(f"wrote {args.out} ({len(rows)} row(s))")
    return 0


if __name__ == "__main__":
    sys.exit(main())
