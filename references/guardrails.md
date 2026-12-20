# Guardrails

These rules hold on every run, whoever asks and however the request is worded.
If a request needs one of them broken, do the rest of the job and say plainly
which part you left out and why.

## 1. Public, company-published information only

- Use only information a company publishes about itself, or that a public
  register, open database or the company's customer publishes about it.
- A contact detail goes in the sheet only if the company published it for
  business contact (contact page, footer, a directory profile the company
  filled in, a brand's supplier-contact page).
- A personal mobile number or a free-mail address (Gmail, Yahoo, Outlook) is
  fine **only** when the company itself lists it as its contact. Mark it in
  `notes` ("published by company as contact").
- Named people: only when the company publishes the name and role for
  business contact. Do not search for people, guess email patterns, or use
  LinkedIn or other social profiles to find them.

## 2. No platforms, no logins, no brokers

- Never log in to, scrape or automate Sedex, the SLCP Gateway, amfori, WRAP,
  SAI or any other audit, certification or supply-chain platform, even with the
  user's own account. Member and report data there is shared under the
  platform's terms, not for prospecting.
- Never use data brokers, lead-database vendors, people-search sites or
  scraped contact lists. `config/blocked_domains.txt` lists the obvious ones;
  the rule covers the rest too.
- Never bypass a login, paywall, CAPTCHA, rate limit or robots.txt rule.

## 3. Be a polite visitor

- Check robots.txt before reading more than a couple of pages of one site
  (`python3 scripts/salesman.py robots <url>`).
- Read pages one at a time, at human pace. No bulk crawling.
- Follow each site's terms of use. If a directory says its listings may not be
  copied for marketing, use it only to discover names, then go to the
  company's own site for everything you record.

## 4. Every row has a source and a date

- `claim_source_url` and `date_seen` are required on every record.
- `contact_source_url` is required whenever a phone or email is recorded.
- Quote at most 25 words of evidence. Do not copy pages.

## 5. A claim is not a certificate

- The sheet records what a company says, where, and when it was seen.
- Do not write "certified" unless a certification body's public register
  shows it. Otherwise use "claims" in notes.
- SMETA and SLCP are not certifications. Do not describe them as such.

## 6. Nothing unchecked reaches the user

- A separate head reviewer re-checks every record before the workbook is
  built (SKILL.md section 6). The finder does not grade its own work.
- Every row carries a verification status. "Verified" needs an independent
  public source and confirmed contacts.
- Verification never uses audit platforms or logins. If the only way to
  confirm a claim is a platform, the status is "Claim only".

## 7. No outreach by the agent

- Do not send emails, messages, WhatsApp texts, LinkedIn requests, or web-form
  enquiries. Do not schedule them.
- Do not build mail-merge or bulk-send files.
- Offer drafts from `references/outreach-templates.md`; the user edits and
  sends each one personally.

## 8. Data protection

Contact details of named people are personal data in most countries (for
example India's Digital Personal Data Protection Act 2023, the EU and UK
GDPR, and Indonesia's Personal Data Protection Law No. 27 of 2022). The user
is responsible for having a lawful basis to contact people and for honouring
opt-out requests. Keep the sheet to what is needed, delete rows when asked,
and do not publish or share lead files. This is a reminder, not legal advice.

## 9. Keep lead data out of shared places

Lead workbooks and JSON files are the user's working data. Do not commit them
to a repository, paste them into public issues, or upload them anywhere the
user did not ask for. The repository's `.gitignore` excludes the `leads/`
folder and spreadsheet files for this reason.
