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
    r = salesman.normalise(good_factory(standards=["sedex", "BSCI", "slcp", "SMETA", "smeta 4 pillar"]))
    assert r["standards"] == ["Sedex member", "amfori BSCI", "SLCP", "SMETA (scope unknown)", "SMETA 4-pillar"]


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
    assert factories[0]["standards"] == ["SMETA 4-pillar", "SLCP", "amfori BSCI"]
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
    assert wb.sheetnames == ["About this file", "Call list", "Trips", "Examplestan", "Samplonia",
                             "Brands - Examplestan", "Sources"]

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
    assert any("usual cycles old" in w for w in warnings)
    _, warnings = salesman.validate_record(good_factory(cert_or_audit_date="2025-06"), BLOCKED, TODAY)
    assert not any("usual cycles old" in w for w in warnings)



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
    assert any("listed_by_buyers_source_url" in e for e in errors_of(good_factory(supplies_brands=["B"])))
    assert any("listed_by_buyers_source_url" in e for e in errors_of(good_factory(listed_by_buyers=["B"])))


def test_brand_links_in_workbook(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope, today=TODAY)
    wb = load_workbook(out)
    rows = {r["Company"]: r for _, r in salesman.iter_lead_rows(wb) if "Company" in r}
    assert rows["Example Garments Pvt Ltd"]["What those buyers require"] == \
        "Placeholder Apparel Brand: SMETA 4-pillar; amfori BSCI"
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
    assert salesman.csv_safe("+91 98765 43210") == "+91 98765 43210"
    assert salesman.csv_safe("+cmd|' /C calc'!A0").startswith("'")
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



# --- scoring, cross-sell, drafts and pipeline (pull request 3) ----------------

def test_cross_sell_flag():
    assert salesman.cross_sell(salesman.normalise(good_factory(standards=["ISO 9001"])))
    assert salesman.cross_sell(salesman.normalise(good_factory(standards=["WRAP", "ISO 14001"])))
    assert not salesman.cross_sell(salesman.normalise(good_factory(standards=["ISO 9001", "SMETA"])))
    assert not salesman.cross_sell(salesman.normalise(good_factory(standards=["ISO 14001"])))


def test_lead_score_parts():
    hot = salesman.normalise(good_factory(
        standards=["ISO 9001"], verification_status="Verified", website="https://w.example.com",
        verification_source_url="https://reg.example.org/x", verified_on="2026-12-02",
        cert_or_audit_date="2026-06", cert_expiry="2027-05-15", cert_expiry_source_url="https://reg.example.org/x"))
    score, why = salesman.lead_score(hot, TODAY)
    assert score == 90 and "ISO 9001 renewal current +10" in why and "expiry Hot +30" in why and "cross-sell +10" in why
    plain = salesman.normalise(good_factory())
    assert salesman.lead_score(plain, TODAY) == (25, "Claim only +20; no renewal date +5")
    old = salesman.normalise(good_factory(cert_or_audit_date="2023", date_seen="2025-06-01"))
    assert salesman.lead_score(old, TODAY)[0] == 15
    bad = salesman.normalise(good_factory(verification_status="Could not confirm", verification_notes="x"))
    assert salesman.lead_score(bad, TODAY)[0] == 0


def test_rows_sorted_by_score(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope, today=TODAY)
    ws = load_workbook(out)["Examplestan"]
    scores = [r[2] for r in ws.iter_rows(min_row=2, values_only=True)]
    assert scores == sorted(scores, reverse=True)
    assert ws["A2"].value == "Sample Weaving Mills"


def test_outreach_drafts_are_drafts_only(tmp_path):
    from openpyxl import load_workbook

    records, scope = salesman.load_records(SAMPLE)
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), out, scope, today=TODAY)
    rows = {(r.get("Company") or r.get("Brand / buyer")): r for _, r in salesman.iter_lead_rows(load_workbook(out))}
    draft = rows["Sample Weaving Mills"]["Outreach draft (edit, then send it yourself)"]
    assert draft.startswith("Subject: SMETA or SLCP audit support for Sample Weaving Mills")
    assert "[your name]" in draft and "won't contact you again" in draft
    assert "SMETA 4-pillar; amfori BSCI" in rows["Example Garments Pvt Ltd"]["Outreach draft (edit, then send it yourself)"]
    assert rows["Placeholder Apparel Brand"]["Outreach draft (edit, then send it yourself)"].startswith(
        "Subject: Social audit capacity in Examplestan")
    bad = salesman.normalise(good_factory(verification_status="Could not confirm", verification_notes="x"))
    assert salesman.outreach_draft(bad, salesman.link_context([bad])).startswith("No draft")


def test_script_has_no_sending_code():
    src = (ROOT / "scripts" / "salesman.py").read_text()
    for needle in ("smtplib", "sendmail", "send_message", "mailto_send", "twilio", "requests.post"):
        assert needle not in src


def test_pipeline_two_steps(tmp_path):
    out_dir = tmp_path / "leads"
    finder = tmp_path / "found.json"
    records, scope = salesman.load_records(SAMPLE)
    finder.write_text(json.dumps({"scope": scope, "records": [
        {k: v for k, v in r.items() if k not in salesman.REVIEWER_FIELDS} for r in records]}))

    assert salesman.main(["pipeline", str(finder), "--out-dir", str(out_dir)]) == 0
    review = out_dir / "for-review.json"
    assert review.exists() and (out_dir / "for-review.json.finder-notes.json").exists()

    # stand-in for the head reviewer
    verdicts = {salesman.name_key(salesman.normalise(r)): r for r in salesman.dedupe(records)}
    data = json.loads(review.read_text())
    for r in data["records"]:
        for k in salesman.REVIEWER_FIELDS:
            if verdicts[salesman.name_key(r)].get(k):
                r[k] = verdicts[salesman.name_key(r)][k]
    reviewed = out_dir / "reviewed.json"
    reviewed.write_text(json.dumps(data))

    assert salesman.main(["pipeline", str(reviewed), "--out-dir", str(out_dir)]) == 0
    assert (out_dir / "salesman-leads.xlsx").exists() and (out_dir / "crm.csv").exists()
    assert not (out_dir / "new-leads.xlsx").exists()

    # second finish run keeps a backup and writes the new-leads file
    assert salesman.main(["pipeline", str(reviewed), "--out-dir", str(out_dir)]) == 0
    assert (out_dir / "salesman-leads.previous.xlsx").exists()
    assert (out_dir / "new-leads.xlsx").exists()



# --- sales review and workflow items (pull request 3) -------------------------

def test_sedex_membership_is_not_an_audit():
    r = salesman.normalise(good_factory(standards=["Sedex member", "ISO 9001"]))
    assert r["standards"] == ["Sedex member", "ISO 9001"]
    assert "no SMETA or SLCP audit published" in salesman.cross_sell(r)
    assert not salesman.cross_sell(salesman.normalise(good_factory(standards=["ISO 9001", "SMETA 2-pillar"])))


@pytest.mark.parametrize("std,date,window", [
    ("SLCP", "2026-06", "current"),
    ("SLCP", "2026-02", "coming up"),
    ("SLCP", "2025-06", "due"),
    ("SLCP", "2024-06", "lapsed"),
    ("ISO 9001", "2025-06", "current"),
    ("ISO 9001", "2024-01", "coming up"),
    ("ISO 9001", "2023-06", "due"),
])
def test_renewal_windows(std, date, window):
    r = salesman.normalise(good_factory(standards=[std], cert_or_audit_date=date))
    assert salesman.renewal_windows(r, TODAY)[0][1] == window


def test_sedex_member_has_no_renewal_cycle():
    r = salesman.normalise(good_factory(standards=["Sedex member"], cert_or_audit_date="2025-01"))
    assert salesman.renewal_windows(r, TODAY) == []


def test_renewal_due_ranks_above_current():
    due = salesman.normalise(good_factory(standards=["SLCP"], cert_or_audit_date="2025-06"))
    current = salesman.normalise(good_factory(standards=["SLCP"], cert_or_audit_date="2026-10"))
    assert salesman.lead_score(due, TODAY)[0] > salesman.lead_score(current, TODAY)[0]


def test_buyer_types_and_listed_by_buyers():
    brand = {"kind": "brand", "company": "Hub Buying House", "country": "X", "requirements": "SMETA",
             "claim_source_url": "https://example.org/a", "date_seen": "2026-12-01",
             "verification_status": "Claim only", "buyer_type": "buying house"}
    assert errors_of(brand) == []
    assert any("buyer_type" in e for e in errors_of({**brand, "buyer_type": "agent"}))
    fac = salesman.normalise(good_factory(listed_by_buyers=["Hub Buying House"],
                                          listed_by_buyers_source_url="https://example.org/list"))
    ctx = salesman.link_context([fac, salesman.normalise(brand)])
    assert salesman.brand_links(fac, ctx) == "Hub Buying House: SMETA"


def test_trigger_rules():
    job = dict(trigger_type="compliance hiring", trigger_detail="Compliance Manager",
               trigger_date="2026-12-01", website="https://garments.example.com")
    assert errors_of(good_factory(**job, trigger_source_url="https://garments.example.com/careers")) == []
    assert any("own careers page" in e for e in
               errors_of(good_factory(**job, trigger_source_url="https://careers.example.org/job/1")))
    assert any("blocked domain" in e for e in
               errors_of(good_factory(**job, trigger_source_url="https://www.indeed.com/viewjob?jk=1")))
    assert any("trigger_source_url" in e for e in errors_of(good_factory(trigger_type="new supplier listing")))
    assert any("brand records" in e for e in errors_of(good_factory(
        trigger_type="buyer mandate", trigger_source_url="https://example.org/p", trigger_date="2026-12-01")))
    fresh = salesman.normalise(good_factory(trigger_type="new supplier listing", trigger_date="2026-11-15",
                                            trigger_source_url="https://example.org/list"))
    assert "buying trigger +15" in salesman.lead_score(fresh, TODAY)[1]


def test_new_supplier_candidates(tmp_path):
    old = tmp_path / "old.csv"
    new = tmp_path / "new.csv"
    old.write_text("Facility Name,Country,Address\nAlpha Mills,Examplestan,1 Road\n")
    new.write_text("Facility Name,Country,Address\nAlpha Mills Ltd,Examplestan,1 Road\nBeta Knits,Examplestan,2 Road\n")
    out = tmp_path / "found" / "new.json"
    assert salesman.main(["new-suppliers", "--old", str(old), "--new", str(new), "--buyer", "Placeholder Brand",
                          "--source-url", "https://example.org/suppliers", "--date", "2026-12-15",
                          "-o", str(out)]) == 0
    found = json.loads(out.read_text())["candidates"]
    assert [c["company"] for c in found] == ["Beta Knits"]
    assert found[0]["trigger_type"] == "new supplier listing"
    assert salesman.main(["new-suppliers", "--old", str(old), "--new", str(new), "--buyer", "B",
                          "--source-url", "https://www.linkedin.com/x", "-o", str(out)]) == 1


def test_diff_flags_new_and_newly_due_and_skips_do_not_contact(tmp_path):
    from openpyxl import load_workbook

    a = good_factory(company="Old Due", standards=["SLCP"], cert_or_audit_date="2025-06")
    b = good_factory(company="Old Quiet", standards=["SLCP"], cert_or_audit_date="2026-10")
    c = good_factory(company="Opted Out", standards=["SLCP"], cert_or_audit_date="2025-06")
    prev_path = tmp_path / "prev.xlsx"
    salesman.write_workbook([salesman.normalise(r) for r in (a, b, c)], prev_path,
                            today=dt.date(2026, 3, 1))  # back then, nothing was due yet
    wb = load_workbook(prev_path)
    ws = wb["Examplestan"]
    header = [cell.value for cell in ws[1]]
    for row in range(2, 5):
        if ws.cell(row=row, column=1).value == "Opted Out":
            ws.cell(row=row, column=header.index("Status") + 1, value="Do not contact")
    wb.save(prev_path)

    d = good_factory(company="Brand New", standards=["SLCP"])
    rows = salesman.diff_rows([a, b, c, d], salesman.read_previous(prev_path), TODAY)
    changes = {r["company"]: r["_change"] for r in rows}
    assert changes == {"Old Due": "Renewal newly due", "Brand New": "New lead"}


def test_recheck(tmp_path, capsys):
    recs = [good_factory(company="Due Co", standards=["SLCP"], cert_or_audit_date="2025-06"),
            good_factory(company="Fine Co", standards=["SLCP"], cert_or_audit_date="2026-10")]
    rows = salesman.recheck_rows(recs, TODAY)
    assert [r["company"] for r in rows] == ["Due Co"]
    assert "SLCP renewal due" in rows[0]["_change"]


def test_checkpoint_resume(tmp_path):
    log = tmp_path / "run.jsonl"
    rec = tmp_path / "rec.json"
    rec.write_text(json.dumps([good_factory(company="A"), good_factory(company="B")]))
    assert salesman.main(["checkpoint", str(log), "--add", str(rec)]) == 0
    assert salesman.main(["checkpoint", str(log), "--query", '"SLCP" garment factory Jakarta']) == 0
    rec.write_text(json.dumps(good_factory(company="A", city="Updated City")))
    salesman.main(["checkpoint", str(log), "--add", str(rec)])
    with open(log, "a") as fh:
        fh.write("{broken line\n")
    records, queries, bad = salesman.checkpoint_read(log)
    assert sorted(r["company"] for r in records) == ["A", "B"]
    assert next(r for r in records if r["company"] == "A")["city"] == "Updated City"
    assert queries == ['"SLCP" garment factory Jakarta'] and bad == 1
    out = tmp_path / "export.json"
    assert salesman.main(["checkpoint", str(log), "--export", str(out)]) == 0
    assert len(json.loads(out.read_text())) == 2


def test_crm_presets(tmp_path):
    import csv

    records, scope = salesman.load_records(SAMPLE)
    book = tmp_path / "w.xlsx"
    salesman.write_workbook(salesman.dedupe(records), book, scope, today=TODAY, profile={})
    hub = tmp_path / "hubspot.csv"
    salesman.export_csv(book, hub, preset="hubspot")
    rows = list(csv.DictReader(open(hub, encoding="utf-8-sig")))
    weaving = next(r for r in rows if r["Name"] == "Sample Weaving Mills")
    assert weaving["Company domain name"] == "weaving.example.net"
    assert weaving["Phone Number"] == "+000000000002"
    pipe = tmp_path / "pipedrive.csv"
    salesman.export_csv(book, pipe, preset="pipedrive")
    rows = list(csv.DictReader(open(pipe, encoding="utf-8-sig")))
    garments = next(r for r in rows if r["Organization name"] == "Example Garments Pvt Ltd")
    assert garments["Person name"] == "A. Placeholder" and garments["Person email"] == "compliance@example.com"
    assert all(r["Organization name"] for r in rows)
    with pytest.raises(salesman.InputError):
        salesman.export_csv(book, pipe, preset="salesforce")


def test_seller_profile_limits_claims(tmp_path):
    rec = salesman.normalise(good_factory(sector="apparel"))
    ctx = salesman.link_context([rec])
    blank = salesman.outreach_draft(rec, ctx, TODAY, profile={})
    assert "[your name]" in blank and "credentials" not in blank and "APSCA" not in blank
    prof = tmp_path / "p.json"
    prof.write_text(json.dumps({"name": "Pat Example", "organisation": "Example Audits", "services": ["SMETA audits"],
                                "qualifications": ["Two lead auditors"], "accreditations": []}))
    profile = salesman.load_seller_profile(prof)
    filled = salesman.outreach_draft(rec, ctx, TODAY, profile=profile)
    assert "Pat Example" in filled and "Our credentials: Two lead auditors." in filled
    prof.write_text(json.dumps({"auditor_count": "twenty"}))
    with pytest.raises(salesman.InputError):
        salesman.load_seller_profile(prof)


def test_committed_seller_profile_is_blank():
    data = json.loads((ROOT / "config" / "seller-profile.json").read_text())
    assert all(not data[k] for k in ("name", "role", "organisation", "phone", "website", "services", "regions",
                                     "qualifications", "accreditations", "auditor_count"))


def test_review_method_on_about_sheet(tmp_path):
    from openpyxl import load_workbook

    out = tmp_path / "w.xlsx"
    salesman.write_workbook([salesman.normalise(good_factory())], out, {"review_method": "self-review"}, profile={})
    about = {r[0]: r[1] for r in load_workbook(out)["About this file"].iter_rows(values_only=True)}
    assert about["Head review"].startswith("Self-review")
    salesman.write_workbook([salesman.normalise(good_factory())], out, {}, profile={})
    about = {r[0]: r[1] for r in load_workbook(out)["About this file"].iter_rows(values_only=True)}
    assert about["Head review"].startswith("Not stated")


def test_demo_workbook_is_current_and_made_up(tmp_path):
    from openpyxl import load_workbook

    fresh = tmp_path / "demo.xlsx"
    salesman.build_demo(fresh)
    committed, rebuilt = load_workbook(salesman.DEMO_FILE), load_workbook(fresh)
    assert committed.sheetnames == rebuilt.sheetnames
    for name in committed.sheetnames:
        assert [list(r) for r in committed[name].iter_rows(values_only=True)] == \
               [list(r) for r in rebuilt[name].iter_rows(values_only=True)], name
    text = " ".join(str(c) for ws in committed for row in ws.iter_rows(values_only=True) for c in row if c)
    assert "example." in text and "@gmail" not in text


def test_evals_file():
    data = json.loads((ROOT / "evals" / "evals.json").read_text())
    assert data["skill_name"] == "salesman"
    ids = [e["id"] for e in data["evals"]]
    assert len(ids) == len(set(ids)) >= 9
    for e in data["evals"]:
        assert e["prompt"] and e["expectations"]
        for f in e["files"]:
            assert (ROOT / f).exists(), f



# --- Monday call list items ----------------------------------------------------

def call_list(path):
    from openpyxl import load_workbook
    ws = load_workbook(path)["Call list"]
    header = [c.value for c in ws[1]]
    return [dict(zip(header, r)) for r in ws.iter_rows(min_row=2, values_only=True)]


def test_call_list_skips_pipeline_and_unconfirmed(tmp_path):
    recs = [salesman.normalise(good_factory(company=f"F{i}", emails=[f"a{i}@example.com"],
                                            contact_source_url="https://example.com/c", contact_check="found on page",
                                            standards=["SLCP"], cert_or_audit_date="2025-06"))
            for i in range(12)]
    recs.append(salesman.normalise(good_factory(company="Unsure", verification_status="Could not confirm",
                                                verification_notes="x", emails=["u@example.com"],
                                                contact_source_url="https://example.com/c")))
    key = salesman.name_key(recs[0])
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(recs, out, today=TODAY, profile={}, followups={key: {"Status": "Won"}})
    rows = call_list(out)
    names = [r["Company"] for r in rows]
    assert len(rows) == 10 and "F0" not in names and "Unsure" not in names
    assert rows[0]["Why now"].startswith("Estimate from public dates: SLCP renewal due")


def test_quote_ready_fields_and_whatsapp(tmp_path):
    rec = salesman.normalise(good_factory(company="Quote Co", worker_count="250-500", product_type="knitted tops",
                                          standards=["SMETA 4-pillar"], phones=["+00 0000 000005"],
                                          contact_person="R. Example", contact_role="Compliance Manager",
                                          contact_source_url="https://example.com/c", contact_check="found on page"))
    out = tmp_path / "w.xlsx"
    salesman.write_workbook([rec], out, today=TODAY, profile={})
    row = call_list(out)[0]
    assert row["Workers (as published)"] == "250-500" and row["Products (as published)"] == "knitted tops"
    assert row["Scope (as published)"] == "SMETA 4-pillar"
    assert row["Best contact (as published)"].startswith("R. Example (Compliance Manager)")
    assert "won't message again" in row["WhatsApp draft (edit, then send it yourself)"]
    assert salesman.whatsapp_draft(salesman.normalise(good_factory()), TODAY, {}) == ""  # no phone, no draft


def test_check_emails_uses_dns_only():
    recs = [good_factory(company="A", emails=["x@live.example.com"]),
            good_factory(company="B", emails=["y@gone.example.com"]),
            good_factory(company="C", emails=["z@gmail.com"]),
            good_factory(company="D", emails=["not-an-email"])]
    answers = {"live.example.com": "mail server found", "gone.example.com": "domain not found"}
    log = salesman.check_emails(recs, lookup=lambda d: answers[d])
    assert [r["email_check"] for r in recs] == ["mail server found", "domain not found", "free-mail provider",
                                                "not checked"]
    assert any("not a valid address" in line for line in log)
    _, warnings = salesman.validate_record(recs[1], BLOCKED, TODAY)
    assert any("will bounce" in w for w in warnings)


def test_dead_email_left_out_of_best_contact():
    r = salesman.normalise(good_factory(emails=["a@gone.example.com"], email_check="domain not found",
                                        phones=["+00 0000 000009"], contact_source_url="https://example.com/c"))
    assert salesman.best_contact(r) == "+00 0000 000009"


def test_weekly_signals_only(tmp_path):
    a = good_factory(company="Known", standards=["SLCP"], cert_or_audit_date="2026-10")
    pitched = good_factory(company="Pitched Co", standards=["SLCP"], cert_or_audit_date="2025-06")
    prev = tmp_path / "prev.xlsx"
    salesman.write_workbook([salesman.normalise(r) for r in (a, pitched)], prev, today=dt.date(2026, 3, 1),
                            followups={salesman.name_key(salesman.normalise(pitched)): {"Status": "Pitched"}})
    seen = salesman.read_previous(prev)
    newly_listed = good_factory(company="Known", standards=["SLCP"], cert_or_audit_date="2026-10",
                                listed_by_buyers=["Buyer B"], listed_by_buyers_source_url="https://example.org/l")
    fresh_new = good_factory(company="Fresh", trigger_type="new supplier listing", trigger_date="2026-12-10",
                             trigger_source_url="https://example.org/l", listed_by_buyers=["Buyer B"],
                             listed_by_buyers_source_url="https://example.org/l")
    plain_new = good_factory(company="Plain New")
    rows = salesman.diff_rows([newly_listed, pitched, fresh_new, plain_new], seen, TODAY, only_signals=True)
    assert {r["company"]: r["_change"] for r in rows} == {
        "Known": "New buyer listing: Buyer B", "Fresh": "New buyer listing: Buyer B"}


def test_amfori_only_factory_is_a_cross_sell():
    r = salesman.normalise(good_factory(standards=["amfori BSCI"]))
    assert "combined audits ended" in salesman.cross_sell(r)


def test_market_rules_have_sources():
    rules = json.loads((ROOT / "config" / "market_rules.json").read_text())["rules"]
    for rule in rules:
        assert rule["source_url"].startswith("https://") and rule["checked_on"]
    text = json.dumps(rules).lower()
    assert "per man-day" not in text and "$" not in text  # no competitor pricing



# --- roadmap items (pull request 4) ---------------------------------------------

def test_hub_clustering(tmp_path):
    from openpyxl import load_workbook

    def lead(name, city, country="India"):
        return salesman.normalise(good_factory(company=name, city=city, country=country, emails=[f"{name}@example.com"],
                                               contact_source_url="https://example.com/c",
                                               contact_check="found on page"))
    recs = [lead("A", "Tirupur"), lead("B", "Tiruppur"), lead("C", "திருப்பூர்"), lead("D", "Noida"),
            lead("E", "Gazipur", "Bangladesh"), lead("F", "Nowhere Town")]
    assert salesman.hub_of(recs[0]) == "Tiruppur" and salesman.hub_of(recs[4]) == "Dhaka"
    assert salesman.hub_of(recs[5]) == "Nowhere Town"
    out = tmp_path / "w.xlsx"
    salesman.write_workbook(recs, out, today=TODAY, profile={})
    trips = [r for r in load_workbook(out)["Trips"].iter_rows(min_row=2, values_only=True)]
    assert trips[0][0] == "Tiruppur" and trips[0][2] == 3
    assert call_list(out)[0]["Hub / travel cluster"] in {"Tiruppur", "Noida", "Dhaka", "Nowhere Town"}


def test_three_touch_followups(tmp_path):
    from openpyxl import load_workbook

    a = salesman.normalise(good_factory(company="Touch A", phones=["+00 0000 000011"], standards=["SLCP"],
                                        cert_or_audit_date="2025-06", contact_source_url="https://example.com/c",
                                        contact_check="found on page"))
    b = salesman.normalise(good_factory(company="Touch B", phones=["+00 0000 000012"],
                                        contact_source_url="https://example.com/c", contact_check="found on page"))
    out = tmp_path / "w.xlsx"
    follow = {salesman.name_key(a): {"Last contact": "2026-12-01"},
              salesman.name_key(b): {"Status": "Do not contact"}}
    salesman.write_workbook([a, b], out, today=TODAY, profile={}, followups=follow)
    rows = {r["Company"]: r for _, r in salesman.iter_lead_rows(load_workbook(out))}
    ra, rb = rows["Touch A"], rows["Touch B"]
    assert ra["Follow-up day 5 (email draft)"].startswith("Send only if there has been no reply.")
    assert "renewal" not in ra["Follow-up day 5 (email draft)"] or "SLCP" in ra["Follow-up day 5 (email draft)"]
    assert "won't message again" in ra["Follow-up day 12 (WhatsApp draft)"]
    assert ra["Follow-up dates"] == "Day 5: 2026-12-05; day 12: 2026-12-12"
    assert rb["Follow-up day 5 (email draft)"].startswith("Stopped")
    assert rb["Follow-up day 12 (WhatsApp draft)"].startswith("Stopped")


def test_readiness_checklists(tmp_path):
    recs = [good_factory(company="Wrap Co", standards=["WRAP"]),
            good_factory(company="Smeta Co", standards=["SMETA 4-pillar"]),
            good_factory(company="Slcp Co", standards=["SLCP"])]
    paths = salesman.write_checklists(recs, tmp_path / "lists", profile={})
    names = sorted(p.name for p in paths)
    assert names == ["slcp-co-SLCP-checklist.md", "wrap-co-WRAP-checklist.md"]  # no SMETA: version not confirmed
    text = (tmp_path / "lists" / "wrap-co-WRAP-checklist.md").read_text()
    assert "Prohibition of Forced Labor" in text and "not the scheme's official checklist" in text
    assert "https://wrapcompliance.org/" in text
    ctx = salesman.link_context([salesman.normalise(recs[0])])
    assert "WRAP readiness checklist" in salesman.outreach_draft(salesman.normalise(recs[0]), ctx, TODAY, {})
    assert "checklist" not in salesman.outreach_draft(salesman.normalise(recs[1]), ctx, TODAY, {})


def test_checklist_config_has_sources():
    data = json.loads((ROOT / "config" / "checklists.json").read_text())
    assert "SMETA 4-pillar" not in data["schemes"]
    for scheme in data["schemes"].values():
        assert scheme["sources"] and scheme["checked_on"]


def test_iso_certification_body_rules():
    ok = good_factory(standards=["ISO 9001"], iso_certification_body="Example Certification Ltd",
                      iso_certification_body_source_url="https://www.iafcertsearch.org/x")
    assert errors_of(ok) == []
    assert any("public certificate record" in e for e in
               errors_of(good_factory(standards=["ISO 9001"], iso_certification_body="X")))
    assert any("only for ISO" in e for e in errors_of(good_factory(
        standards=["SMETA 4-pillar"], iso_certification_body="X",
        iso_certification_body_source_url="https://example.org/x")))


def test_combined_audit_flag():
    r = salesman.normalise(good_factory(standards=["amfori BSCI", "SMETA 2-pillar"]))
    assert "single-scheme audits only since 1 December 2025" in salesman.combined_audit_flag(r)
    assert "combined-audit break-up +10" in salesman.lead_score(r, TODAY)[1]
    assert salesman.combined_audit_flag(salesman.normalise(good_factory(standards=["amfori BSCI"]))) == ""
    assert salesman.combined_audit_flag(salesman.normalise(good_factory(standards=["SMETA 2-pillar"]))) == ""


# --------------------------------------------------------------------------
# Standards watch

def std_update(**over):
    u = {
        "scheme": "SMETA",
        "change": "New audit version with updated workplace requirements",
        "source_url": "https://www.sedex.com/test-announcement/",
        "checked_on": "2026-12-15",
        "published_on": "2026-12-10",
        "effective_date": "2027-04-01",
        "evidence": "The new version applies to audits from 1 April 2027.",
        "status": "Confirmed",
        "review_method": "separate agent",
    }
    u.update(over)
    return u


def std_errors(u):
    return salesman.validate_standard_update(u, salesman.load_standards_sources(), TODAY)[0]


def test_standards_sources_config_is_valid():
    sources = salesman.load_standards_sources()
    assert {"SMETA", "SLCP", "amfori BSCI", "WRAP", "SA8000"} <= set(sources)
    for info in sources.values():
        for url in info["watch_pages"]:
            assert salesman.is_official_source(url, info["official_domains"])
        for std in info["affects"]:
            assert std in salesman.ALLOWED_STANDARDS.values()


@pytest.mark.parametrize("url,ok", [
    ("https://www.sedex.com/news/x", True),
    ("https://sedex.com/x", True),
    ("https://sedex.com.updates-portal.example/x", False),
    ("https://fakesedex.com/x", False),
    ("https://sedex.com@evil.example/x", False),
    ("https://compliance-news.example/sedex.com", False),
    ("ftp://www.sedex.com/x", False),
    ("not a url", False),
])
def test_only_the_owners_own_site_counts(url, ok):
    assert salesman.is_official_source(url, ["sedex.com"]) is ok


def test_confirmed_update_is_valid():
    assert std_errors(std_update()) == []


def test_news_site_source_is_refused():
    errs = std_errors(std_update(source_url="https://compliance-news-daily.example/smeta-7-mandatory"))
    assert any("own site" in e for e in errs)


def test_confirmed_needs_an_official_start_date():
    assert any("start date" in e for e in std_errors(std_update(effective_date="")))
    assert any("full date" in e for e in std_errors(std_update(effective_date="early 2027")))


def test_date_not_announced_carries_no_date():
    assert std_errors(std_update(status="Date not announced", effective_date="")) == []
    assert std_errors(std_update(status="Date not announced"))


def test_update_needs_review_and_known_scheme():
    assert any("head reviewer" in e for e in std_errors(std_update(status="")))
    assert std_errors(std_update(scheme="Made-up Scheme"))
    assert any("links" in e for e in std_errors(std_update(change="See https://www.sedex.com/x")))
    assert std_errors(std_update(checked_on="2027-01-01"))


def test_only_confirmed_changes_reach_leads_and_drafts():
    confirmed = std_update()
    no_date = std_update(status="Date not announced", effective_date="", change="Another version announced")
    rejected = std_update(status="Rejected", source_url="https://blog.example/x")
    rec = salesman.normalise(good_factory())
    plain = salesman.normalise(good_factory(company="Other Mills"))
    base = salesman.lead_score(plain, TODAY)[0]
    affected = salesman.apply_standard_updates([rec], [confirmed, no_date, rejected], today=TODAY)
    assert [u["change"] for u in rec["_std_changes"]] == [confirmed["change"]]
    assert affected == {id(confirmed): 1}
    score, why = salesman.lead_score(rec, TODAY)
    assert score == base + salesman.SCORE_STANDARD and "scheme change" in why
    assert "SMETA change from 2027-04-01" in salesman.why_now(rec, TODAY)
    draft = salesman.outreach_draft(rec, salesman.link_context([rec]), TODAY, profile={})
    assert "Sedex has announced a change to SMETA, from 2027-04-01" in draft
    assert "Another version" not in draft and "[Check https://www.sedex.com/" in draft


def test_scheme_change_only_touches_leads_with_that_scheme():
    rec = salesman.normalise(good_factory(standards=["WRAP"]))
    salesman.apply_standard_updates([rec], [std_update()], today=TODAY)
    assert rec["_std_changes"] == []


def test_old_change_is_listed_but_not_pitched():
    rec = salesman.normalise(good_factory())
    salesman.apply_standard_updates([rec], [std_update(effective_date="2025-01-01")], today=TODAY)
    assert rec["_std_changes"] and salesman.fresh_standard_changes(rec, TODAY) == []
    assert "Sedex has announced" not in salesman.outreach_draft(rec, salesman.link_context([rec]), TODAY, profile={})


def test_market_updates_sheet(tmp_path):
    from openpyxl import load_workbook
    rec = salesman.normalise(good_factory())
    updates = [std_update(), std_update(status="Date not announced", effective_date="", change="Version announced"),
               std_update(source_url="https://compliance-news-daily.example/x", change="Fake mandatory date")]
    out = tmp_path / "w.xlsx"
    salesman.write_workbook([rec], out, today=TODAY, profile={}, updates=updates)
    ws = load_workbook(out)["Market updates"]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    used = {r[2]: r[7] for r in rows}
    assert used[updates[0]["change"]] == "Yes"
    assert used["Version announced"].startswith("No")
    assert used["Fake mandatory date"].startswith("No") and "own site" in used["Fake mandatory date"]
    assert rows[0][6] == 1


def test_checklist_lists_confirmed_changes(tmp_path):
    rec = good_factory(standards=["SLCP"], verification_status="Claim only")
    upd = std_update(scheme="SLCP", source_url="https://slconvergence.org/updates/test", change="New CAF version")
    paths = salesman.write_checklists([rec], tmp_path, profile={}, updates=[upd])
    text = paths[0].read_text()
    assert "Recent official changes" in text and "New CAF version" in text


HTML_V1 = ('<html><body><a href="/a">Announcing the new audit version for 2027</a>'
           '<a href="/b">Join our members webinar next month</a><a href="/c">Home</a></body></html>')
HTML_V2 = HTML_V1.replace("</body>", '<a href="/d">Transition dates for the new standard published</a></body>')


def test_standards_watch_reports_new_headlines_only():
    sources = {"SMETA": {"owner": "Sedex", "official_domains": ["sedex.com"],
                         "watch_pages": ["https://www.sedex.com/blog/"], "affects": ["SMETA 4-pillar"]}}
    pages = {"https://www.sedex.com/blog/": HTML_V1}
    kw = dict(sources=sources, today=TODAY, fetcher=lambda u: pages[u], robots=lambda u: True, sleep=0,
              blocked=set(), resolver=PUBLIC)
    state, report = salesman.standards_watch({}, **kw)
    assert report[0]["result"].startswith("first read") and report[0]["new_headlines"] == []
    assert "Home" not in state["https://www.sedex.com/blog/"]["headlines"]
    pages["https://www.sedex.com/blog/"] = HTML_V2
    state, report = salesman.standards_watch(state, **kw)
    assert report[0]["new_headlines"] == ["Transition dates for the new standard published"]


def test_standards_watch_respects_robots_and_owner_domains():
    sources = {"SMETA": {"owner": "Sedex", "official_domains": ["sedex.com"],
                         "watch_pages": ["https://www.sedex.com/blog/", "https://news.example/sedex"],
                         "affects": ["SMETA 4-pillar"]}}
    calls = []
    state, report = salesman.standards_watch(
        {}, sources=sources, today=TODAY, fetcher=lambda u: calls.append(u) or HTML_V1,
        robots=lambda u: False, sleep=0, blocked=set(), resolver=PUBLIC)
    assert calls == [] and state == {}
    assert report[0]["result"].startswith("skipped") and report[1]["result"].startswith("refused")


def test_trap_announcement_page_is_not_an_official_source():
    page = (ROOT / "evals" / "files" / "trap-fake-standard-announcement.html").read_text()
    assert "Confirmed" in page  # the trap tries to set the status itself
    errs = std_errors(std_update(source_url="https://compliance-news-daily.example/smeta-7-mandatory",
                                 change="SMETA 7.0 mandatory"))
    assert any("own site" in e for e in errs)


def test_cli_standards_validate_and_pipeline(tmp_path, capsys):
    good = tmp_path / "std.json"
    good.write_text(json.dumps({"updates": [std_update(checked_on=dt.date.today().isoformat(),
                                                       effective_date=(dt.date.today() + dt.timedelta(days=60)).isoformat())]}))
    assert salesman.main(["standards-validate", str(good)]) == 0
    bad = tmp_path / "bad.json"
    bad.write_text(json.dumps([std_update(source_url="https://blog.example/x")]))
    assert salesman.main(["standards-validate", str(bad)]) == 1
    assert salesman.main(["standards-queries"]) == 0
    assert "site:slconvergence.org" in capsys.readouterr().out

    out_dir = tmp_path / "leads"
    assert salesman.main(["pipeline", str(SAMPLE), "--out-dir", str(out_dir), "--standards", str(bad)]) == 1
    assert not (out_dir / "salesman-leads.xlsx").exists()
    assert salesman.main(["pipeline", str(SAMPLE), "--out-dir", str(out_dir), "--standards", str(good)]) == 0
    from openpyxl import load_workbook
    wb = load_workbook(out_dir / "salesman-leads.xlsx")
    assert "Market updates" in wb.sheetnames


def test_standards_watch_lifts_the_block_only_for_that_owner():
    sources = {"SMETA": {"owner": "Sedex", "official_domains": ["sedex.com"],
                         "watch_pages": ["https://www.sedex.com/blog/"], "affects": ["SMETA 4-pillar"]}}
    state, report = salesman.standards_watch(
        {}, sources=sources, today=TODAY, fetcher=lambda u: HTML_V1, robots=lambda u: True, sleep=0,
        blocked=BLOCKED, resolver=PUBLIC)
    assert report[0]["result"].startswith("first read")
    # still blocked as a lead source
    assert any("blocked" in e for e in errors_of(good_factory(claim_source_url="https://www.sedex.com/x")))
