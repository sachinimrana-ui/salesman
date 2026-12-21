# Record schema

Input to `scripts/salesman.py` is a JSON file holding a list of records (or an
object with a `records` list and an optional `scope` object). Each record is
one company.

## Fields

| Field | Type | Required | Meaning |
|---|---|---|---|
| `kind` | `"factory"` or `"brand"` | yes | Sheet type. |
| `company` | text | yes | Name as the company writes it. |
| `country` | text | yes | Country of the facility (factories) or the sourcing country the brand page covers (brands). |
| `city` | text | no | City or industrial area. |
| `state` | text | no | State or province. |
| `sector` | text | no | For example apparel, footwear, leather, home textiles. |
| `standards` | list of text | factories: yes | Standards the company publicly claims. Allowed values are in `ALLOWED_STANDARDS` in `scripts/salesman.py` (case-insensitive, common spellings mapped). `Sedex member` is platform membership, not an audit. SMETA is `SMETA 2-pillar`, `SMETA 4-pillar` or `SMETA (scope unknown)`. |
| `buyer_type` | `brand`, `retailer`, `buying house`, `sourcing office` | no | Buyer records only. |
| `product_type` | text | no | Products, as the company publishes them. |
| `worker_count` | text | no | Workforce size as published (for example "250-500"). Never estimated. |
| `requirements` | text | brands: yes | What the brand asks of suppliers, in your words (for example "SMETA 4-pillar or amfori BSCI for tier 1"). |
| `claim_evidence` | text, at most 25 words | factories: yes | Short quote showing the claim. |
| `claim_source_url` | URL | yes | Page that shows the claim or requirement. |
| `cert_or_audit_date` | `YYYY-MM-DD`, `YYYY-MM` or `YYYY` | no | Only if the company publishes it. |
| `contact_person` | text | no | Only if the company publishes the name for business contact. |
| `contact_role` | text | no | As published. |
| `phones` | list of text | no | As published. |
| `emails` | list of text | no | As published. |
| `website` | URL | no | Company home page. |
| `contact_page` | URL | no | Brands: supplier-contact or vendor-onboarding page. |
| `contact_source_url` | URL | if phones or emails are given | Page where the contact details were published. |
| `date_seen` | `YYYY-MM-DD` | yes | Date you read the source. |
| `notes` | text | no | Anything a reader should know: doubts, old claims, "published by company as contact". |
| `cert_expiry` | `YYYY-MM-DD` | no | Certificate expiry date from a public register or the certificate itself. |
| `cert_expiry_source_url` | URL | if `cert_expiry` is given | Where the expiry date was seen. |
| `listed_by_buyers` | list of text | no | Brands, retailers or buying houses that publicly list the factory as a supplier. Factories only. (`supplies_brands` is still accepted.) |
| `listed_by_buyers_source_url` | URL | if `listed_by_buyers` is given | The buyer's published supplier list or Open Supply Hub page that shows the link. (`brand_link_source_url` is still accepted.) |
| `trigger_type` | `new supplier listing`, `compliance hiring`, `buyer mandate` | no | A public sign of fresh audit demand. See SKILL.md section 3. |
| `trigger_detail` | text | no | One line, for example "newly listed by Buyer B". |
| `trigger_source_url` | URL | with a trigger | A compliance-hiring trigger must be on the company's own website. |
| `trigger_date` | `YYYY-MM-DD` | with a trigger | When the signal was seen. |
| `iso_certification_body` | text | no | The body that issued an ISO certificate, from a public certificate record. ISO only. |
| `iso_certification_body_source_url` | URL | with `iso_certification_body` | The public certificate record. |
| `email_check` | `mail server found`, `no mail server found`, `domain not found`, `free-mail provider`, `not checked` | no | Set by `check-emails` (DNS only). |
| `contact_check` | `found on page`, `not found`, `not checked` | if phones or emails are given | Whether every phone and email appears on `contact_source_url`. Set by `check-contacts` or the reviewer. |
| `verification_status` | `Verified`, `Partly verified`, `Claim only`, `Could not confirm` | yes | The head reviewer's verdict. See SKILL.md section 6. |
| `verification_source_url` | URL | for Verified and Partly verified | The independent source the reviewer checked (for example IAF CertSearch, a brand supplier list, Open Supply Hub). For Verified it must not be the company's own site. |
| `verified_on` | `YYYY-MM-DD` | for Verified and Partly verified | Date of the review. |
| `verification_notes` | text | for Partly verified and Could not confirm | What could not be confirmed, and why. |

Put `review_method` (`separate agent` or `self-review`) in the file's `scope`
object after the head review. The workbook's About sheet reports it.

## Scheme changes (`leads/standards-updates.json`)

A list of changes, or an object with an `updates` list. The standards scout
fills in everything but `status`; the head reviewer sets `status` after
re-opening `source_url`. See SKILL.md section 8.

| Field | Format | Required | Notes |
|---|---|---|---|
| `scheme` | `SMETA`, `SLCP`, `amfori BSCI`, `WRAP`, `SA8000` | yes | A scheme in `config/standards_sources.json`. |
| `change` | text, 200 characters at most | yes | What changed, in your own words. No links. |
| `source_url` | URL | yes | A page on the scheme owner's own domain. Anything else is refused. |
| `checked_on` | `YYYY-MM-DD` | yes | When the page was read. A warning after 90 days. |
| `published_on` | `YYYY-MM-DD` | no | The date on the owner's page, if it shows one. |
| `effective_date` | `YYYY-MM-DD` | for Confirmed | The start date the owner's page gives. Never estimated. |
| `evidence` | text, 25 words at most | for Confirmed | A short quote from the owner's page. |
| `status` | `Confirmed`, `Date not announced`, `Rejected` | yes, after review | Only Confirmed changes reach scores, drafts and checklists. |
| `review_method` | `separate agent`, `self-review` | for Confirmed | Who reviewed it. |
| `reviewer_notes` | text | no | Why a change was not confirmed. |

## Example

See `examples/sample_leads.json`. All names, numbers and addresses there are
made up and use reserved example domains.
