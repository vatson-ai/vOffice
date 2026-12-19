# Skill rounds: facts the models add

Goal: a model that uses the `office-files` skill puts only facts from the
request into the file. Live runs showed models adding years ("Q3 2024"),
reasons ("strong demand in service"), extra slides (a Q4 outlook), em dashes
and Title Case titles, and typing rates into formulas instead of input cells.

## How it is measured

- Six English business briefs in
  `examples/fixture-agent/evals/quality/briefs.ts`: a cash plan (workbook), a
  sales review (deck), an expense policy (document), an invoice list (CSV), a
  budget against actual (workbook) and a board update (deck). Each prompt gives
  every figure, date and name the file may hold.
- Deterministic checks in `examples/fixture-agent/evals/quality/checks.ts` and
  `results.ts`, on the last tool input that made a file:
  - `invented`: years, quarters, months, days, dates, numbers, ids, names,
    acronyms, causes ("driven by") and judging words ("strong") that are not in
    the prompt. Workbooks and CSV files may only repeat prompt figures as
    values; decks and documents may also show a figure derived from two prompt
    figures (a sum, a difference, a ratio, a percentage change).
  - `topics`: a slide or heading on a topic the prompt did not ask for, or
    more slides than asked.
  - `emDash`, `sentenceCase`, `placeholders`, `coverage` (figures the file
    must show).
  - `inputs` (workbooks): each rate is a labelled `input` cell that a formula
    reads, and no formula types the rate.
  - `results` (workbooks): IronCalc computes the spec, and the closing cash or
    the total variance the brief implies must appear among the results.
- `savedFile` reads the last successful create call’s output path from the
  session sandbox at turn end. The quality eval requires the local target.
  It records the saved bytes’ SHA-256 and length, checks Office package entry
  integrity and readback coverage, and checks workbook results in the saved
  formula caches. The tool-input checks above still run.
- Live lane: `FIXTURE_MODEL=<gateway model> pnpm --filter office-fixture-agent eval:quality -- --json > out.json`,
  then `node examples/fixture-agent/scripts/quality-summary.mjs out.json`.
  Offline: `quality-checks.eval.ts` runs the checks on clean and seeded inputs
  (part of `pnpm test`).
- Models through the AI Gateway: `openai/gpt-5.4-mini` and
  `anthropic/claude-sonnet-4.6`, one run per brief per round. The counts below
  are from the final version of the checks, run again on every round's saved
  tool inputs, so the rounds compare on one scale.

## Rounds

"Pass" = briefs that pass every check (of 6). "Invented" = invented facts over
all six files. "Skill" = runs in which the model loaded the skill (of 6).

| Round | Change | gpt-5.4-mini pass / invented / skill | claude-sonnet-4.6 pass / invented / skill |
|---|---|---|---|
| 0 | Baseline (skill as on main) | 2 / 9 / 3 | 1 / 10 / 4 |
| 1 | Facts section rewritten as a checklist (no new periods, causes, judging words, names, topics); rates are input cells; sentence case and no dashes stated with examples | 2 / 7 / 5 | 3 / 2 / 4 |
| 2 | Judging words also in titles and notes, with a before and after example; no chart points that were not given; the file's own `title` in sentence case; sentence case in the spec's title `.describe()` texts | 3 / 2 / 4 | 2 / 9 / 3 |
| 3 | `create_workbook` returns the computed values; the skill says to check them; no next-period dates; no reasons for a place; no extra chart series | 4 / 0 / 5 | 3 / 9 / 3 |
| 4 | Each create tool's description says to load the skill first and to add no facts | 4 / 0 / 6 | 5 / 0 / 6 |
| 5 | Dash rule names titles and gives a comma example | 4 / 0 / 5 | 5 / 1 / 6 |

## What the rounds showed

- The models often did not load the skill: in rounds 0 to 3 they skipped it
  in 17 of 48 runs, and those runs held 19 of the 48 invented facts
  (regional figures for a chart, "Q3" next steps, reasons why a city fits).
  One sentence in each tool description (round 4) made both models load it
  in 23 of 24 runs since, and the same sentence states the facts rule where
  every turn sees it.
- gpt-5.4-mini reached 0 invented facts in rounds 3, 4 and 5.
  claude-sonnet-4.6 had 0 in round 4 and 1 in round 5 (a speaker note called
  the renewal "the single most significant near-term risk"). The stop rule
  (0 for both models in two rounds in a row) was not met in five rounds.
- The checks undercount judgements: the same note also said the runway
  "provides meaningful buffer", which no word list catches.
- Remaining failures are not invented facts: gpt-5.4-mini twice wrote cash
  plans whose formulas read the wrong row (opening cash from the salaries
  row), and did not fix them although the tool result showed the wrong
  computed values; it also typed the growth rate into formulas once. Sonnet
  wrote a spaced dash in one title.

## Skill size

`SKILL.md`: 6,621 bytes (1,198 words) on main, 8,220 bytes (1,473 words)
after the rounds above, about 2,000 tokens when loaded. The four create tool
descriptions grew by about 40 words each; they are sent on every turn.

# Second set (2026-11-22): no-data briefs, dates, findings

Our blind A/B review lost mostly on faithfulness: on
briefs that give no figures, the files held invented figures, names, dates,
limits and invoices with no marked placeholder; decks and policies were padded
with claims the brief did not make; dates fell in 2024 and 2025 (the model's
guess at "now"); and a 12-slide deck went out with two warnings unfixed and
empty section slides.

## What changed

- **Today's date:** every create tool result says "Today is <date in the
  mount's locale> (<ISO date>). Never assume a year: use the dates in the
  request, or today's.", from the runtime clock, and names the years before
  this one that the file holds. The skill has a short `Dates` section.
- **Missing facts:** the skill and the tool descriptions say: ask once, or
  build the structure with each missing fact marked `[[Like this]]` (the
  spec's placeholder mark from the engine change in PR #6), never plausible
  data; a placeholder only for what the request asks the file to show; a
  no-data file is as short as one with data. Results count and name the
  placeholders, and bracket-placeholder warnings are no longer findings.
- **No padding:** no rule, clause, introduction or slide the request did not
  ask for; length follows content; `section` slides only past ten slides.
- **Findings:** results say "Fix these before you give the file to the person
  ... until none is left. If one cannot be fixed, tell the person which one and
  why." (and that the file is binary: gpt-5.4-mini had tried `edit_file` on a
  .pptx). A `final: true` flag was not added: an `ERROR` already makes no file,
  so the flag would only block warnings, and the rounds show warnings are fixed
  without it.
- **Checks:** four no-data briefs (the benchmark's board update, quarterly
  update, budget against actual, invoice list; their text verbatim). For them,
  `placeholders` must reach a minimum count, and `invented` also counts every
  row label or CSV value that is not a structure word or a prompt word. Text
  in brackets states no fact everywhere; today's date is allowed. If the first
  turn makes no file, the eval sends one neutral follow-up in the same session
  ("I have no more details to give. Please make the file now.") and logs
  `asked=1`. Each run also logs the findings left in the last file.

## Rounds

`anthropic/claude-opus-4.6` and `openai/gpt-5.4-mini` through the AI Gateway,
one run per brief per round, 10 briefs (6 with data, 4 without). "Invented" =
all briefs; "no-data invented / placeholders" = the four no-data briefs;
"left" = findings in the last file; "asked" = no-data briefs answered with a
question first.

| Round | Change | Opus pass / invented / no-data invented / placeholders / left / asked | gpt-5.4-mini pass / invented / no-data invented / placeholders / left / asked |
|---|---|---|---|
| Benchmark | Skill as on this branch before the set (Opus only, 4 no-data briefs) | - / - / every brief / 0 / 2 (board) / 1 | not run |
| 1 | Dates, missing facts, no padding, findings to fix | 7 / 1 / 1 / 77 / 0 / 1* | 7 / 0 / 0 / 26 / 0 / 2* |
| 2 | Follow-up in the same session; "do not edit the file itself"; eval timeout 600 s; no-data decks up to 8 slides | 8 / 0 / 0 / 113 / 0 / 1 | 9 / 0 / 0 / 49 / 0 / 1 |
| 3 | Placeholders only for what is asked; no-data structure as short as with data | 8 / 4 / 2 / 81 / 3 / 1 | 10 / 0 / 0 / 46 / 3 / 0 |
| 4 | Marker `[[...]]` (PR #6); no long-figure warning for a placeholder stat | 7 / 4 / 4 / 79 / 0 / 1 | 8 / 3 / 3 / 38 / 3 / 2 |

\* Round 1 sent the follow-up in a new session (an eval bug), so those briefs
made no file: Opus invoice list, gpt-5.4-mini board update (timeout) and
budget against actual.

## What the rounds showed

- **No invented data on no-data briefs.** In the 29 no-data runs that made a
  file, neither model wrote a figure, name, date, limit or invoice row; all
  marked them (7 to 113 placeholders per round and model). The benchmark run
  had invented them in every no-data file.
- **The remaining "invented" items are mostly the checks' false positives**,
  read one by one: speaker notes that tell the presenter what to do ("Record
  the vote", "Confirm whether the timeline is on track"), a placeholder label
  "EBITDA", a note "e.g. enter 0.10 for 10%", and gpt-5.4-mini notes such as
  "Placeholder slide because no results were provided" (a note about how the
  file was made, which the skill forbids). One real judgement: Opus round 3
  called a renewal "significant" in a note of the with-data board deck.
- **Asking first:** both models usually ask for the invoice data before
  writing the CSV, then write a header and one placeholder row after the
  neutral follow-up. That is the asked-for behaviour.
- **Findings left:** 0 in rounds 1 and 2. In round 3 both models left three
  "long for a big number" warnings on placeholder stats, a false warning now
  filtered. In round 4 gpt-5.4-mini left three "Placeholder text" warnings on
  its own meta notes and did not explain them.
- **Not about this set:** with-data briefs pass as before; the misses are the
  threshold input not read by a formula (both models, one round each) and a
  revenue figure missing from one gpt-5.4-mini sales deck.
- **Today's date:** no run wrote a year outside the brief's or today's.

## Skill size

`SKILL.md`: 8,220 bytes (1,473 words) before this set, 9,428 bytes (1,693
words) after it, about 2,300 tokens when loaded. The create tool descriptions
grew by about 35 words each.
