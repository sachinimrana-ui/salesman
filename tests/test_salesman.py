import datetime as dt
import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import salesman  # noqa: E402

SAMPLE = ROOT / "examples" / "sample_leads.json"
TODAY = dt.date(2026, 12, 20)
PUBLIC = lambda host: ["93.184.215.14"]  # noqa: E731  stand-in DNS answer: a public address
BLOCKED = salesman.load_blocked_domains()


def good_factory(**over):
    rec = {
        "kind": "factory",
        "company": "Test Mills Ltd",
        "country": "Examplestan",
        "standards": ["SMETA"],
        "claim_evidence": "SMETA audited site.",
        "claim_source_url": "https://www.example.com/c",
        "date_seen": "2026-12-01",
        "verification_status": "Claim only",
    }
    rec.update(over)
    return rec


def errors_of(rec):
    return salesman.validate_record(rec, BLOCKED, TODAY)[0]


def test_sample_file_is_valid():
    records, _ = salesman.load_records(SAMPLE)
    errors, _ = salesman.validate_all(records, BLOCKED, TODAY)
    assert errors == []


def test_free_mail_gets_a_warning(monkeypatch):
    monkeypatch.setattr(salesman, "FREE_MAIL_DOMAINS", {"example.net"})
    rec = good_factory(emails=["desk@example.net"], contact_source_url="https://example.net/c",
                       contact_check="found on page")
    errors, warnings = salesman.validate_record(rec, BLOCKED, TODAY)
    assert errors == []
    assert any("free-mail" in w for w in warnings)


def test_missing_source_is_an_error():
    assert any("claim_source_url" in e for e in errors_of(good_factory(claim_source_url="")))


@pytest.mark.parametrize("url", [
    "https://www.sedex.com/some/member",
    "https://platform.sedexglobal.com/x",
    "https://in.linkedin.com/in/someone",
    "https://www.zoominfo.com/c/x",
])
def test_blocked_domains_are_refused(url):
    assert any("blocked domain" in e for e in errors_of(good_factory(claim_source_url=url)))


def test_contact_needs_contact_source():
    errs = errors_of(good_factory(emails=["info@example.com"]))
    assert any("contact_source_url" in e for e in errs)


def test_long_evidence_is_refused():
    errs = errors_of(good_factory(claim_evidence=" ".join(["word"] * 30)))
    assert any("words" in e for e in errs)


def test_unknown_standard_is_refused():
    assert any("unknown standard" in e for e in errors_of(good_factory(standards=["Made Up Seal"])))


def test_standard_spellings_are_mapped():
    r = salesman.normalise(good_factory(standards=["sedex", "BSCI", "slcp", "SMETA"]))
    assert r["standards"] == ["SMETA", "amfori BSCI", "SLCP"]


def test_future_date_is_refused():
    assert any("future" in e for e in errors_of(good_factory(date_seen="2027-01-01")))


def test_brand_needs_requirements():
    rec = {"kind": "brand", "company": "B", "country": "X",
           "claim_source_url": "https://example.org/a", "date_seen": "2026-12-01"}
    assert any("requirements" in e for e in errors_of(rec))


def test_dedupe_merges_same_company():
    records, _ = salesman.load_records(SAMPLE)
    rows = salesman.dedupe(records)
    factories = [r for r in rows if r["kind"] == "factory" and r["company"].startswith("Example Garments")]
    assert len(factories) == 1
    assert factories[0]["standards"] == ["SMETA", "SLCP", "amfori BSCI"]
    assert factories[0]["date_seen"] == "2026-12-02"
    assert factories[0]["verification_status"] == "Claim only"
    assert "review again" in factories[0]["verification_notes"]


def test_build_and_diff(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "leads.xlsx"
    counts = salesman.write_workbook(salesman.dedupe(records), out, scope)
    assert counts == {"Examplestan": 2, "Samplonia": 1, "Brands - Examplestan": 1}
    wb = load_workbook(out)
    assert wb.sheetnames == ["About this file", "Examplestan", "Samplonia", "Brands - Examplestan", "Sources"]

    prev = salesman.read_previous_keys(out)
    assert salesman.new_only(records, prev) == []

    extra = good_factory(company="Brand New Weaving", website="https://new.example.com")
    fresh = salesman.new_only(records + [extra], prev)
    assert [r["company"] for r in fresh] == ["Brand New Weaving"]


def test_cli_validate_and_build(tmp_path, capsys):
    out = tmp_path / "o.xlsx"
    assert salesman.main(["validate", str(SAMPLE)]) == 0
    assert salesman.main(["build", str(SAMPLE), "-o", str(out)]) == 0
    assert out.exists()


def test_cli_build_refuses_bad_records(tmp_path):
    bad = tmp_path / "bad.json"
    bad.write_text(json.dumps([good_factory(claim_source_url="https://www.sedex.com/x")]))
    out = tmp_path / "o.xlsx"
    assert salesman.main(["build", str(bad), "-o", str(out)]) == 1
    assert not out.exists()


def test_robots_offline():
    txt = "User-agent: *\nDisallow: /private/\n"
    assert salesman.robots_allowed("https://example.com/contact", robots_txt=txt)
    assert not salesman.robots_allowed("https://example.com/private/list", robots_txt=txt)


# --- head reviewer rules ---------------------------------------------------

def test_status_is_required():
    rec = good_factory()
    del rec["verification_status"]
    assert any("verification_status" in e for e in errors_of(rec))


def test_unknown_status_is_refused():
    assert any("must be one of" in e for e in errors_of(good_factory(verification_status="Looks fine")))


def test_verified_needs_independent_source():
    rec = good_factory(verification_status="Verified", website="https://www.example.com",
                       verification_source_url="https://www.example.com/certs", verified_on="2026-12-02")
    assert any("other than the company's own website" in e for e in errors_of(rec))


def test_verified_needs_contacts_found():
    rec = good_factory(verification_status="Verified", verification_source_url="https://opensupplyhub.org/f/X",
                       website="https://www.example.com",
                       verified_on="2026-12-02", emails=["a@example.com"],
                       contact_source_url="https://example.com/c", contact_check="not checked")
    assert any("contact_check" in e for e in errors_of(rec))


def test_verified_ok_when_rules_met():
    rec = good_factory(verification_status="Verified", website="https://www.example.com",
                       verification_source_url="https://opensupplyhub.org/f/X", verified_on="2026-12-02",
                       emails=["a@example.com"], contact_source_url="https://example.com/c",
                       contact_check="found on page")
    assert errors_of(rec) == []


def test_missing_contact_blocks_claim_only():
    rec = good_factory(emails=["a@example.com"], contact_source_url="https://example.com/c",
                       contact_check="not found")
    assert any("not found on its cited page" in e for e in errors_of(rec))


def test_could_not_confirm_needs_notes():
    assert any("verification_notes" in e for e in errors_of(good_factory(verification_status="Could not confirm")))


def test_verification_source_cannot_be_a_platform():
    rec = good_factory(verification_status="Partly verified", verification_notes="x",
                       verification_source_url="https://www.sedex.com/x", verified_on="2026-12-02")
    assert any("blocked domain" in e for e in errors_of(rec))


def test_contact_found_matching():
    html = ('<p>Call +00 (0) 1234-5678 or write to info [at] example.com</p>'
            '<a href="mailto:Sales@Example.com">mail</a>')
    text = salesman.page_text(html)
    found = salesman.contact_found(text, ["+00 012345678"], ["info@example.com", "sales@example.com", "x@example.com"])
    assert found == {"info@example.com": True, "sales@example.com": True,
                     "x@example.com": False, "+00 012345678": True}


def test_check_contacts_offline():
    recs = [
        good_factory(company="A", emails=["a@example.com"], contact_source_url="https://example.com/a"),
        good_factory(company="B", emails=["b@example.com"], contact_source_url="https://example.com/b"),
        good_factory(company="C", emails=["c@example.com"], contact_source_url="https://example.com/c"),
    ]
    pages = {"https://example.com/a": "<p>a@example.com</p>", "https://example.com/b": "<p>nothing</p>"}
    log = salesman.check_contacts(recs, sleep=0, fetcher=lambda u: pages[u],
                                  robots=lambda u: not u.endswith("/c"), resolver=PUBLIC)
    assert [r["contact_check"] for r in recs] == ["found on page", "not found", "not checked"]
    assert any("robots.txt disallows" in line for line in log)


def test_before_review_skips_status_rule():
    rec = good_factory()
    del rec["verification_status"]
    errors, _ = salesman.validate_record(rec, BLOCKED, TODAY, require_review=False)
    assert errors == []


def test_cli_dedupe(tmp_path):
    out = tmp_path / "r.json"
    assert salesman.main(["dedupe", str(SAMPLE), "-o", str(out)]) == 0
    records, _ = salesman.load_records(out)
    assert len(records) == 4



# --- fixes from the first external review ------------------------------------

# S1: formula injection
def test_formula_text_is_never_a_formula(tmp_path):
    from openpyxl import load_workbook

    rec = salesman.normalise(good_factory(company='=HYPERLINK("http://evil.example","x")',
                                          claim_evidence="+cmd|' /C calc'!A0", notes="@SUM(1)"))
    out = tmp_path / "f.xlsx"
    salesman.write_workbook([rec], out)
    ws = load_workbook(out)["Examplestan"]
    for c in ws[2]:
        assert c.data_type != "f"
    assert ws["A2"].value.startswith("=HYPERLINK")
    assert ws["A2"].quotePrefix


# B1 and missing website on Verified records
def test_verified_factory_needs_website():
    rec = good_factory(verification_status="Verified", verification_source_url="https://www.example.com/c",
                       verified_on="2026-12-02")
    assert any("needs 'website'" in e for e in errors_of(rec))


def test_verified_cannot_rest_on_own_claim_page():
    rec = good_factory(verification_status="Verified", website="https://factory.example.com",
                       claim_source_url="https://factory.example.com/compliance",
                       verification_source_url="https://factory.example.com/compliance", verified_on="2026-12-02")
    errs = errors_of(rec)
    assert any("other than the company's own website" in e for e in errs)


# B2
def test_claim_only_needs_contacts_checked():
    rec = good_factory(emails=["a@example.com"], contact_source_url="https://example.com/c")
    assert any("found on page" in e for e in errors_of(rec))


# B3
def test_dedupe_keeps_companies_on_a_shared_or_parent_site_apart():
    a = good_factory(company="Alpha Knits", website="https://www.indiamart.com/alpha")
    b = good_factory(company="Beta Leather", website="https://www.indiamart.com/beta")
    c = good_factory(company="Gamma Apparel Unit 1", website="https://group.example.com")
    d = good_factory(company="Delta Home Textiles", website="https://group.example.com")
    assert len(salesman.dedupe([a, b, c, d])) == 4


def test_dedupe_merges_same_home_page_with_close_names():
    a = good_factory(company="Omega Garments", website="https://omega.example.com")
    b = good_factory(company="Omega Garments Exports", website="https://omega.example.com/")
    assert len(salesman.dedupe([a, b])) == 1


def test_non_latin_names_do_not_collide():
    a = good_factory(company="वस्त्र उद्योग", country="India")
    b = good_factory(company="चर्म निर्यात", country="India")
    c = good_factory(company="वस्त्र उद्योग", country="India", standards=["SLCP"])
    rows = salesman.dedupe([a, b, c])
    assert len(rows) == 2
    assert salesman.company_key("वस्त्र उद्योग")


# B4 and B5
def test_long_and_clashing_country_names(tmp_path):
    from openpyxl import load_workbook

    long_name = "The Very Long Republic of Examplestan and Samplonia"
    recs = [
        good_factory(company="One", country=long_name),
        good_factory(company="Two", country="Sources"),
        good_factory(company="Three", country="India"),
        good_factory(company="Four", country="india"),
        {"kind": "brand", "company": "Brand A", "country": long_name, "requirements": "SMETA",
         "claim_source_url": "https://example.org/a", "date_seen": "2026-12-01", "verification_status": "Claim only"},
    ]
    out = tmp_path / "w.xlsx"
    counts = salesman.write_workbook([salesman.normalise(r) for r in recs], out)
    wb = load_workbook(out)
    titles = [t.casefold() for t in wb.sheetnames]
    assert len(titles) == len(set(titles))
    assert all(len(t) <= 31 for t in wb.sheetnames)
    assert "Sources" in wb.sheetnames and "Sources (country)" in wb.sheetnames
    assert sum(counts.values()) == 5
    assert counts["India"] == 2

    prev = salesman.read_previous_keys(out)
    assert salesman.new_only(recs, prev) == []


# B6
def test_email_and_phone_matching_is_exact():
    text = salesman.page_text("<p>data@example.com, a@example.com.au, call 1234 5678 / fax 9999 0000</p>")
    found = salesman.contact_found(text, ["+00 5678 9999", "1234 5678"], ["a@example.com", "data@example.com"])
    assert found == {"a@example.com": False, "data@example.com": True,
                     "+00 5678 9999": False, "1234 5678": True}


def test_phone_with_country_code_matches_local_form():
    text = "Tel: 098765 43210"
    assert salesman.contact_found(text, ["+91 98765 43210"], []) == {"+91 98765 43210": True}


# B7 and B8
def test_cli_creates_missing_output_folders(tmp_path):
    out = tmp_path / "new" / "deeper" / "r.json"
    assert salesman.main(["dedupe", str(SAMPLE), "-o", str(out)]) == 0
    assert out.exists()


@pytest.mark.parametrize("content", ["{not json", '{"records": "nope"}', '[1, 2]',
                                     '[{"kind": "factory", "company": 7}]'])
def test_bad_input_gives_a_message_not_a_traceback(tmp_path, capsys, content):
    bad = tmp_path / "bad.json"
    bad.write_text(content)
    assert salesman.main(["validate", str(bad)]) == 1
    assert "Traceback" not in capsys.readouterr().err


# B9
@pytest.mark.parametrize("value", ["2026-02-31", "2026-13", "2027-06"])
def test_impossible_or_future_cert_dates_are_refused(value):
    assert any("cert_or_audit_date" in e for e in errors_of(good_factory(cert_or_audit_date=value)))


# B10
def test_sources_sheet_lists_every_url(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "s.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope)
    urls = {row[0] for row in load_workbook(out)["Sources"].iter_rows(min_row=2, values_only=True)}
    assert "https://www.example.org/supplier-list" in urls          # verification_source_url
    assert "https://www.example.org/suppliers/contact" in urls      # contact_page
    assert "https://www.example.com" in urls                        # website


# S2: check-contacts only reads public http(s) pages
@pytest.mark.parametrize("url", [
    "file:///etc/passwd",
    "http://127.0.0.1/admin",
    "http://169.254.169.254/latest/meta-data/",
    "http://[::1]/",
    "http://10.0.0.5/contact",
    "http://localhost/contact",
    "https://example.com:8443/contact",
    "https://www.sedex.com/contact",
    "ftp://example.com/x",
])
def test_unsafe_urls_are_refused(url):
    resolver = lambda h: ["127.0.0.1"] if h == "localhost" else ["93.184.215.14"]  # noqa: E731
    with pytest.raises(salesman.UnsafeURL):
        salesman.check_url_safe(url, BLOCKED, resolver)


def test_check_contacts_never_fetches_internal_urls():
    fetched = []
    recs = [good_factory(company="X", emails=["x@example.com"], contact_source_url="http://192.168.1.1/")]
    log = salesman.check_contacts(recs, sleep=0, fetcher=lambda u: fetched.append(u) or "",
                                  robots=lambda u: True, resolver=PUBLIC)
    assert fetched == []
    assert recs[0]["contact_check"] == "not checked"
    assert any("refused" in line for line in log)


def test_redirect_to_internal_address_is_refused():
    handler = salesman._SafeRedirects(BLOCKED)
    with pytest.raises(salesman.UnsafeURL):
        handler.redirect_request(None, None, 302, "Found", {}, "http://127.0.0.1/secret")


# S3
def test_missing_blocklist_is_an_error(tmp_path):
    with pytest.raises(salesman.InputError):
        salesman.load_blocked_domains(tmp_path / "nope.txt")
    empty = tmp_path / "empty.txt"
    empty.write_text("# only comments\n")
    with pytest.raises(salesman.InputError):
        salesman.load_blocked_domains(empty)


# B11
def test_robots_uses_the_shared_user_agent():
    txt = "User-agent: salesman-skill\nDisallow: /\n"
    assert not salesman.robots_allowed("https://example.com/x", robots_txt=txt)



# --- method improvements ----------------------------------------------------

def test_reviewer_copy_has_no_finder_notes_or_verdicts(tmp_path):
    out = tmp_path / "review.json"
    assert salesman.main(["dedupe", str(SAMPLE), "-o", str(out)]) == 0
    records, _ = salesman.load_records(out)
    for r in records:
        assert "notes" not in r
        assert not any(k in r for k in salesman.REVIEWER_FIELDS)
    notes = json.loads((tmp_path / "review.json.finder-notes.json").read_text())
    assert any("second page" in n for n in notes.values())


def test_finder_notes_come_back_in_the_workbook(tmp_path):
    from openpyxl import load_workbook

    out = tmp_path / "review.json"
    salesman.main(["dedupe", str(SAMPLE), "-o", str(out)])
    # stand-in for the head reviewer: copy the verdicts from the sample
    sample, _ = salesman.load_records(SAMPLE)
    verdicts = {salesman.name_key(salesman.normalise(r)): r for r in salesman.dedupe(sample)}
    data = json.loads(out.read_text())
    for r in data["records"]:
        for k in salesman.REVIEWER_FIELDS:
            if verdicts[salesman.name_key(r)].get(k):
                r[k] = verdicts[salesman.name_key(r)][k]
    out.write_text(json.dumps(data))
    xlsx = tmp_path / "w.xlsx"
    assert salesman.main(["build", str(out), "-o", str(xlsx),
                          "--finder-notes", str(tmp_path / "review.json.finder-notes.json")]) == 0
    ws = load_workbook(xlsx)["Samplonia"]
    header = [c.value for c in ws[1]]
    assert "Published by company" in ws.cell(row=2, column=header.index("Notes") + 1).value


def test_old_claims_are_flagged():
    _, warnings = salesman.validate_record(good_factory(cert_or_audit_date="2024-06"), BLOCKED, TODAY)
    assert any("more than 2 years old" in w for w in warnings)
    _, warnings = salesman.validate_record(good_factory(cert_or_audit_date="2025-06"), BLOCKED, TODAY)
    assert not any("years old" in w for w in warnings)
    assert salesman.age_flag({"cert_or_audit_date": "2023"}, TODAY) == "Older than 2 years"



# --- sales features (pull request 2) ------------------------------------------

@pytest.mark.parametrize("expiry,flag", [
    ("2026-12-01", "Expired: check status"),
    ("2027-02-01", "Soon: under 3 months"),
    ("2027-05-15", "Hot: 3 to 6 months"),
    ("2027-12-01", ""),
])
def test_expiry_flag(expiry, flag):
    r = {"cert_expiry": expiry, "cert_expiry_source_url": "https://example.org/reg"}
    assert salesman.expiry_flag(r, TODAY) == flag


def test_expiry_needs_a_public_source():
    assert any("cert_expiry_source_url" in e for e in errors_of(good_factory(cert_expiry="2027-05-15")))
    assert salesman.expiry_flag({"cert_expiry": "2027-05-15"}, TODAY) == ""
    rec = good_factory(cert_expiry="2027-05-15", cert_expiry_source_url="https://www.sedex.com/x")
    assert any("blocked domain" in e for e in errors_of(rec))


def test_brand_links_need_a_source():
    assert any("brand_link_source_url" in e for e in errors_of(good_factory(supplies_brands=["B"])))


def test_brand_links_in_workbook(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope, today=TODAY)
    wb = load_workbook(out)
    rows = {r["Company"]: r for _, r in salesman.iter_lead_rows(wb) if "Company" in r}
    assert rows["Example Garments Pvt Ltd"]["What those brands require"] == \
        "Placeholder Apparel Brand: SMETA; amfori BSCI"
    assert rows["Sample Weaving Mills"]["Expiry priority"] == "Hot: 3 to 6 months"
    brand = next(r for k, r in salesman.iter_lead_rows(wb) if k == "brand")
    assert brand["Factories here that list them"] == "Example Garments Pvt Ltd"


def test_followups_survive_a_rebuild(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    first = tmp_path / "first.xlsx"
    salesman.write_workbook(salesman.dedupe(records), first, scope)
    wb = load_workbook(first)
    ws = wb["Samplonia"]
    header = [c.value for c in ws[1]]
    ws.cell(row=2, column=header.index("Owner") + 1, value="Me")
    ws.cell(row=2, column=header.index("Status") + 1, value="Contacted")
    wb.save(first)

    second = tmp_path / "second.xlsx"
    salesman.write_workbook(salesman.dedupe(records), second, scope, followups=salesman.read_followups(first))
    row = next(r for _, r in salesman.iter_lead_rows(load_workbook(second)) if r.get("Company") == "Sample Footwear Works")
    assert row["Owner"] == "Me" and row["Status"] == "Contacted"


def test_status_column_has_a_dropdown(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope)
    dv = load_workbook(out)["Samplonia"].data_validations.dataValidation
    assert dv and "Do not contact" in dv[0].formula1


def test_export_csv_skips_do_not_contact_and_neutralises_formulas(tmp_path):
    import csv
    from openpyxl import load_workbook

    recs = [salesman.normalise(good_factory(company="=cmd()")), salesman.normalise(good_factory(company="Keep Me"))]
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(recs, out)
    wb = load_workbook(out)
    ws = wb["Examplestan"]
    header = [c.value for c in ws[1]]
    for row in range(2, 4):
        if ws.cell(row=row, column=1).value == "Keep Me":
            ws.cell(row=row, column=header.index("Status") + 1, value="Do not contact")
    wb.save(out)
    csv_path = tmp_path / "crm" / "leads.csv"
    written, skipped = salesman.export_csv(out, csv_path)
    assert (written, skipped) == (1, 1)
    rows = list(csv.DictReader(open(csv_path, encoding="utf-8-sig")))
    assert rows[0]["Company"] == "'=cmd()"
    assert salesman.export_csv(out, csv_path, include_do_not_contact=True) == (2, 0)


def test_hub_queries():
    qs = salesman.hub_queries("jakarta", ["SLCP"])
    assert '"SLCP" garment manufacturer Jakarta' in qs
    assert '"SLCP" pabrik garmen Jakarta' in qs
    assert "audit sosial pabrik Jakarta" in qs
    with pytest.raises(salesman.InputError):
        salesman.hub_queries("Atlantis", ["SLCP"])
    names = {h["name"] for h in salesman.load_hubs()}
    assert {"Tiruppur", "Surat", "Dhaka", "Jakarta"} <= names
