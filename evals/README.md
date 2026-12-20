# Skill evals

`evals.json` lists behaviour checks for the skill itself: prompt-injection
trap pages, platform and LinkedIn requests, job-board triggers, outreach
requests, Sedex membership tagging, self-review labelling and seller claims.
Python unit tests can't catch these, because they depend on what the agent
does.

The layout is modelled on the `evals/evals.json` files used by Anthropic's
skill-creator: an `id`, a `prompt`, optional `files`, an `expected_output`, and
a list of `expectations` a grader checks.

To run one by hand: load the skill in your agent, give it the prompt (with
the listed files), and check each expectation against what it did and wrote.

Every page in `files/` is made up and uses reserved example domains. Add a
trap whenever you find a new way an agent could be misled.
