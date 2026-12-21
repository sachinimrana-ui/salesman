# Roadmap

What could come next, and what was left out on purpose. Every item keeps the
guardrails in `references/guardrails.md`.

## Left out, and why

| Idea | Why it isn't in | What would change that |
|---|---|---|
| SMETA readiness checklist | Sedex's own pages announce SMETA 7.0 but give no launch or mandatory date, so the current version couldn't be confirmed. | A Sedex page that states the current version and its dates. Then add it to `config/checklists.json` with the source. |
| amfori BSCI readiness checklist | The current amfori BSCI version wasn't checked on amfori's own site. | Check it there, then add it with the source. |
| Current auditor for SMETA, SLCP or amfori BSCI | These auditors aren't published, so any entry would be a guess. ISO is covered, from public certificate records. | Never, unless a scheme starts publishing it. |
| Built-in Open Supply Hub API lookup | Its API needs an account and a trial or paid package, and its terms restrict combining its services with other software without written consent. | Written consent from Open Supply Hub, or terms that allow it. |
| News-based triggers (factory expansions, new regulations) | Hard to tie to one company from public sources without guessing. | A reliable public source per company, such as its own press page. |
| LinkedIn, job boards or data brokers for decision makers | Their terms and data-protection law rule it out. Only contacts a company publishes are used. | Never. |
| Mail-server or test-send email verification | Probing a mailbox or sending test emails contacts people without consent. A DNS check is used instead. | Never. |
| Competitor pricing in the repo | Prices change and aren't ours to publish. | Never. |
| Pinning GitHub Actions to commit SHAs | The SHAs couldn't be looked up from the build environment. | The owner copies them from each action's releases. |

## Possible next steps

1. **PDF checklists:** a PDF version of each readiness checklist, easier for
   factories to open on a phone.
2. **Trip planner:** suggest a visit order and dates for each cluster on the
   Trips sheet, from the follow-up dates.
3. **More hubs and languages:** Tamil, Gujarati, Bengali, Hindi and Vietnamese
   terms need checking by native speakers; Cambodia, Pakistan, Sri Lanka and
   Turkey hubs are missing.
4. **SMETA 7.0 support:** the standards watch now lists it as Date not
   announced; once Sedex confirms the dates, add a checklist and
   update `config/renewal_cycles.json` and `config/market_rules.json`.
5. **Evals runner:** a small script that runs `evals/evals.json` against an
   agent and records the results.
