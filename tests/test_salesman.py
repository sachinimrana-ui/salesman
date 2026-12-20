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
    rec = good_factory(emails=["desk@example.net"], contact_source_url="https://example.net/c")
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
    factories = [r for r in rows if r["kind"] == "factory" and r["country"] == "Examplestan"]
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
    assert counts == {"Examplestan": 1, "Samplonia": 1, "Brands - Examplestan": 1}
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
                                  robots=lambda u: not u.endswith("/c"))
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
    assert len(records) == 3
