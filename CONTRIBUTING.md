# Contributing and reviewing

Reviews from people and from AI models are both welcome. Open an issue for a
finding, or a pull request for a change.

## Hard rules for every contribution

- **No lead data.** No real company names found by running the skill, no
  contacts, no spreadsheets or JSON exports of results. Examples must use
  made-up names and reserved domains (`example.com`, `example.org`,
  `example.net`).
- **Do not weaken the guardrails** without a clear reason in the pull request.
  Making them stricter needs no special justification.
- **No code that sends messages**, submits forms, logs in to sites, or crawls
  sites in bulk.

## Review checklist

If you are reviewing this repository (human or AI), please look at:

1. **Method.** Does `SKILL.md` lead an agent to accurate, sourced records?
   Where would an agent likely go wrong, guess, or overstate a claim?
2. **Head reviewer.** Can a record reach the user marked higher than the
   evidence supports? Can the reviewer stage be skipped or fooled by the
   finder's notes?
3. **Guardrails.** Can any instruction be read as permission to scrape a
   platform, use personal data the company did not publish, or send outreach?
   Are any rules missing for a country's data-protection or anti-spam law?
4. **Sources.** Are the sources in `references/sources.md` public, current and
   used within their terms? Are any wrong or out of date?
5. **Script.** Does `scripts/salesman.py` validate what `SKILL.md` promises?
   Look for records that should fail but pass, de-duplication mistakes, and
   anything that could leak data.
6. **Usability.** Can a compliance professional with no coding background
   install and run it from the README?

Please report what you checked, what you found, and how sure you are. Point to
the file and line.

## Skill evals

`evals/evals.json` holds behaviour checks for the skill itself, with made-up
trap pages in `evals/files/` (prompt injection, platform logins, LinkedIn,
job-board triggers, bulk outreach, Sedex membership, self-review, seller
claims). Add a trap whenever you find a new way an agent could be misled.

## Development

```bash
pip install -r requirements.txt pytest
pytest -q
```

Keep the script to the Python standard library plus `openpyxl`.
