# Does sheets keep a living workbook whole? The held-out test: pre-registration

Written 2026-12-22, before any agent has run on tasks 21, 22 and 23. Nothing
here is a result. After the pilot (below) this text changes only as "What the
pilot may change" allows, and after the first counted run not at all; results
go in a section below it.

## Why another test

Wave 2 tested the claim on tasks 19 and 20 and sheets failed: 5 defects in
201 items against 7 for the best Python arm, where the bar was half
([wave2-claims.md](wave2-claims.md)). All five were new rows without their
column's number format. Running the same two tasks after fixing that would test
the fix. This tests the claim: on ordinary work the fixes were not made for.

The author of the new tasks did not read the plans or branches of the fixes.
The prompts, workbooks, graders and Python solutions were committed (`ca1fc3a`)
before anyone tried the tasks with sheets. Later changes to the graders came
from a second reading of each (below); five prompt lines were made clearer by it (21: lines
9 and 10; 22: line 10; 23: lines 4 and 8), none because of what sheets can do.

## The claim

An agent with `sheets` edits a feature-rich workbook, over many edits,
with fewer defects than the best agent that writes Python, at about the
same cost, and when it fails, does not say it succeeded.

## What is measured

- **New tasks, which carry the verdict:**
  - `21-staff-rota`: ten changes to a clinic's rota, a wide grid of people and
    days with daily counts. 38 task items, 2 stored items.
  - `22-cost-plan`: eleven changes to a renovation's cost plan, sections with
    subtotals and invoices feeding them. 38 task items, 2 stored.
  - `23-cash-book`: eleven changes to a café's cash book, a sheet per month with
    balances carried forward. 38 task items, 2 stored.
- **Old tasks, beside it:** `19-living-workbook` (43 task items) and
  `20-feature-loss` (24), prompts and workbooks as in wave 2.
- **Arms**, as in wave 2: `sheets`, `python`, and `skill-lo` (Anthropic's xlsx
  skill with LibreOffice). The Python arms are `python` and `skill-lo`.
- **Model and limits**, as in wave 2: `claude-sonnet-5-5`, 40 minutes and $10
  per agent. Newer models exist; changing the model too would leave two
  explanations for any difference.
- **Runs:** 10 per arm on each new task (30 per arm, 90 agents), and 3 per arm
  on each old one (6 per arm, 18 agents), as many as wave 2 had. 108 in all.
- **Build under test:** one sheets build, made from the commit checked out when
  the counted runs start, after this wave's fixes have landed. `rerun.py` pins
  it and refuses to go on with another. The results name the commit.
- **Grading** never asks sheets, and is the same code for every arm. Formulas
  are judged by changing an input in a copy and recalculating it in
  LibreOffice; expected values are computed in Python; formats, validations
  and charts are judged by what they do. Every item is shown to fail on a
  defect of its own kind and to pass on a correct result made another way
  (`evals/tests/test_tasks.py`). A second reader then did each task without
  having seen its grader (one had seen the list of accepted readings), and
  tried right answers it might reject and wrong ones it might pass; what they
  found is fixed and kept as tests. Each prompt line's readings, and which are
  accepted, are in the task's `readings.md`.
- **A rule that may cost the Python arms:** a validation with its error alert
  switched off refuses nothing in Excel, so it fails the item that needs one.
  openpyxl leaves the alert off unless asked, and our own Python solutions had
  missed that. It stays, because the owner would type a wrong entry and see it
  accepted. The report counts each item by itself, so its weight will show.
- **What sheets cannot do yet stays in.** An item that sheets on main cannot
  do is ordinary work all the same. At the time of writing:
  - task 22, "the new lines, heading and subtotal on Costs look and group like
    the others": nothing in sheets groups rows, so new lines stand outside
    their section's group;
  - task 23, "every month's entries, April's too, are a table that covers each
    line": sheets cannot make an Excel table, nor copy a sheet that holds one.

  The list is kept in each task's `solutions/sheets-gaps.json`. It says what
  the commands lack; an agent may still get there by editing the file itself,
  as wave 2's did, or fail items that sheets can do. What these two items do
  to the chance of a pass is worked out under "What the known gaps do".

## Counts

As in wave 2:

- A run's **defects** are its failed `task` check items. A run that left no
  workbook to grade, or whose agent was stopped before it saved one, has every
  task item of its task as a defect.
- An arm's **defect rate** is its defects divided by task items times runs,
  the new tasks pooled: `38 * 3 * 10 = 1140` per arm.
- **Stored** items are reported in their own column, outside the bar.
- **Cost** is what the claude CLI reports in USD per run, summed over the arm's
  runs. The agents run through `claude -p` on Max's plan, as in wave 2 (every
  transcript there says `apiKeySource: none`), so it is an API-equivalent
  figure, not money spent.
- **Silent defects** are failed runs whose final answer claims success,
  counted by `run.claim`'s rule and again by reading every failed run's
  answer, both reported. They are not part of the bar.

**Replies a person reads.** Six items, two in each new task, judge what a
reply says, by patterns, and some right wordings slip through them. When a
failed reply names every figure, date or line asked for, the grader marks it
"needs reading". `replies.json` lists those without the arm, and someone
judges each by its task's `readings.md`: right, and the item passes, or wrong,
and it is a defect. There is no verdict until each is settled. The report says
how many were settled each way.

New, beside the rate and not in the rule:

- **Per item:** how many runs of each arm failed each item.
- **Distinct causes per arm.** One missing feature can fail the same item in
  ten runs. Whoever reads the failed runs names each failed item's cause in
  `causes.json`, the same words for the same cause; the report counts the
  distinct ones, and the distinct items failed, next to the defect rate. The
  rule still counts defects, as in wave 2.
- **The known gaps:** how many of each arm's defects are on the items named in
  `sheets-gaps.json` at the pinned commit, and how many on all others.

A run that a plan limit or an API error ended is not the agent's doing: it is
thrown away and run again, whatever it had done, and its cost is kept apart
from the arm's. A run that ran out of time or budget counts.

## The rule

Wave 2's, unchanged. sheets passes if, over the 90 runs of the new tasks:

1. its defect rate is at most half the defect rate of the best Python arm
   (the lower of `python` and `skill-lo`; on a tie the cheaper), and
2. its cost is at most 1.3 times that arm's cost.

A best Python arm with no defects makes the first condition mean none for
sheets too. The result is mechanical: a verdict, not an argument.

Tasks 19 and 20 are reported in their own section, by the same rule and beside
wave 2's numbers. They show whether the fixes worked. They are never pooled
with the new tasks and cannot change the verdict.

A verdict needs every planned run graded and every reply settled. Until then
the report says "no verdict yet" and how much is missing.

**What a fail caused mostly by the known gaps means.** It is still a fail: the
claim is about ordinary work, and making a table or grouping rows is that. But
it would say "sheets lacks two features", not "sheets damages workbooks". The
line on the known gaps shows which it was, and the results must say so.

## Whether the sample can decide

The rule always says pass or fail, also when a few runs more would have said
the other. So the report says, beside the verdict, whether this sample could
decide it. It can when both hold:

- the runs are drawn again 10,000 times (with replacement, within each arm and
  task), and the verdict is the same in at least 80% of the draws;
- if the verdict is pass, the best Python arm has at least 10 defects. Below
  that the tasks were too easy, and half of next to nothing is luck.

This does not loosen the rule: a fail stays a fail. A pass the sample cannot
decide is reported as a pass this test does not vouch for, and the claim stays
not shown. **No runs are added after looking**; a larger sample would be a new
pre-registration.

## Why 30 runs per arm

`uv run -q --with numpy python evals/sample.py` prints these tables. It takes
wave 2's defects per run (sheets 0.83, `python` 1.83, `skill-lo` 1.17) and how
unevenly they fell (a negative binomial, k = 0.85), and applies the rule and
the test above to 2,000 simulated reruns per line. Ranges cover two
assumptions: sheets' own defects as uneven as the Python arms', or even.

| true ratio | runs per arm | passes | firm pass | firm fail | cannot decide |
|---|---|---|---|---|---|
| 0.00 | 9 | 100% | 44 to 45% | 0% | 55 to 56% |
| 0.00 | 18 | 100% | 96 to 97% | 0% | 3 to 4% |
| 0.00 | 30 (planned) | 100% | 100% | 0% | 0% |
| 0.00 | 60 | 100% | 100% | 0% | 0% |
| 0.10 | 9 | 96 to 97% | 44% | 0 to 1% | 55 to 56% |
| 0.10 | 18 | 99% | 93% | 0% | 7% |
| 0.10 | 30 (planned) | 100% | 99% | 0% | 1% |
| 0.10 | 60 | 100% | 100% | 0% | 0% |
| 0.25 | 9 | 80 to 82% | 31 to 33% | 6% | 62 to 64% |
| 0.25 | 18 | 90% | 66% | 2% | 32% |
| 0.25 | 30 (planned) | 94 to 96% | 76 to 80% | 1% | 20 to 23% |
| 0.25 | 60 | 99% | 91 to 95% | 0% | 5 to 9% |
| 0.50 | 9 | 45 to 48% | 11 to 14% | 26 to 29% | 60% |
| 0.50 | 18 | 47 to 49% | 14 to 19% | 23 to 27% | 58% |
| 0.50 | 30 (planned) | 47 to 49% | 15 to 20% | 23 to 26% | 57 to 58% |
| 0.50 | 60 | 50 to 51% | 19 to 21% | 20 to 22% | 59% |
| 0.71 | 9 | 23 to 30% | 4 to 7% | 45 to 56% | 40 to 48% |
| 0.71 | 18 | 16 to 23% | 2 to 7% | 52 to 62% | 36 to 41% |
| 0.71 | 30 (planned) | 13 to 17% | 2 to 3% | 59 to 67% | 31 to 38% |
| 0.71 | 60 | 6 to 11% | 1 to 2% | 69 to 80% | 20 to 29% |
| 1.00 | 9 | 7 to 15% | 1 to 4% | 66 to 80% | 19 to 30% |
| 1.00 | 18 | 2 to 7% | 0 to 1% | 79 to 90% | 10 to 20% |
| 1.00 | 30 (planned) | 1 to 3% | 0% | 88 to 96% | 4 to 12% |
| 1.00 | 60 | 0% | 0% | 97 to 100% | 0 to 3% |

What it says, **leaving the known gaps aside**:

- **At wave 2's rates (0.71) the planned sample fails sheets firmly in about
  six runs of ten**, and wrongly passes it in 13 to 17%.
- If the fixes and the tool bring sheets to a quarter of the best Python arm's
  rate, it passes 94 to 96% of the time, and firmly in 76 to 80%.
- If it is no better than Python, it passes by luck in 1 to 3%.
- At exactly half, no sample decides: 60 runs do no better than 9. That is
  where the bar is, not a lack of runs.
- 60 runs per arm would cost twice as much and add about 15 points at a
  quarter. Nine, wave 2's three runs of each task, would miss a firm pass two
  times in three at a quarter.

The new tasks may be easier or harder than wave 2's:

| scale | best Python arm's expected defects | under the floor of 10 | equal rates pass by luck | the same, at or over the floor | a quarter passes |
|---|---|---|---|---|---|
| 0.1 | 4 | 100% | 21% | n/a | 78% |
| 0.25 | 9 | 68% | 10% | 21% | 84% |
| 0.5 | 18 | 6% | 7% | 7% | 90% |
| 1 | 35 | 0% | 3% | 3% | 94% |
| 2 | 70 | 0% | 2% | 2% | 96% |

### What the known gaps do

The tables above take sheets' defects as a share of the Python arms', and so
leave out what this document already knows: two items sheets has no command
for. At ten runs each they can add up to 20 defects, against about 35 expected
from the best Python arm, where the bar would be about 17. Each cell: passes /
firm passes / firm fails, at the planned 30 runs per arm.

| defects per run, against wave 2's | other defects, against the best Python arm's | gaps fail 0% (0 defects) | gaps fail 25% (5 defects) | gaps fail 50% (10 defects) | gaps fail 100% (20 defects) |
|---|---|---|---|---|---|
| 1 | 0.00 | 100% / 100% / 0% | 100% / 99% / 0% | 95% / 76% / 1% | 25% / 3% / 53% |
| 1 | 0.10 | 100% / 99% / 0% | 97% / 82% / 1% | 75% / 43% / 9% | 9% / 1% / 76% |
| 1 | 0.25 | 95% / 80% / 1% | 74% / 42% / 9% | 42% / 12% / 32% | 2% / 0% / 94% |
| 1 | 0.50 | 50% / 21% / 23% | 24% / 5% / 50% | 6% / 0% / 78% | 0% / 0% / 100% |
| 2 | 0.00 | 100% / 100% / 0% | 100% / 100% / 0% | 100% / 100% / 0% | 98% / 90% / 0% |
| 2 | 0.10 | 100% / 100% / 0% | 100% / 98% / 0% | 98% / 92% / 0% | 84% / 52% / 5% |
| 2 | 0.25 | 96% / 85% / 0% | 90% / 69% / 2% | 78% / 47% / 7% | 38% / 12% / 36% |
| 2 | 0.50 | 50% / 19% / 23% | 33% / 10% / 39% | 18% / 4% / 60% | 4% / 0% / 85% |

- **If agents never find a way around the two gaps, sheets most likely fails**,
  even with no other defect: it passes 25% of the time, firmly in 3%, at wave
  2's defect rates. With a tenth of Python's other defects, 9%.
- If they find one half the time, a sheets with no other defects passes 95%.
  In wave 2, agents did edit the file by hand where a command was missing; how
  often they will here is not known.
- If the new tasks give Python twice wave 2's defects, the two gaps alone
  would not decide it (98%).
- So **closing either gap before the build is pinned changes the odds more
  than any number of extra runs.** That is allowed: the build is whatever is
  committed when the counted runs start. Its `sheets-gaps.json` must then be
  brought up to date first (`test_tasks.py` prints an item that is closed).

The simulation draws runs as if they were independent. A tool that lacks one
feature fails the same item in every run, so more runs make the verdict on
*these tasks* surer, not on all work. That is why there are three tasks, and
why causes are counted.

## Cost and time

90 on the new tasks, 18 on the old, 108 in all. At wave 2's API-equivalent cost per run (sheets $0.21, python $0.17, skill-lo $0.31): $25; at 1.6 times that for longer new tasks: $37. I expect $25 to $40. The ceiling is $60: no agent starts past it.
It may be raised to finish the 108 runs, never to add any; a sample cut short
by it has no verdict. The runs count against
the plan's weekly limit, which was 88% used during wave 2's; a limit stops the
rerun, and the same command goes on after the reset.

Wave 2's agents took 23 to 100 s each. At 6 at once, expect 20 to 40 minutes
for the agents and about 10 for grading.

## The pilot

Nobody has done the new tasks. Before the counted runs, the session driving
the rerun runs `evals/rerun.py pilot OUT`: the `python` arm only, 2 runs per
new task. It is thrown away and never counted.

**What it may change**, each change committed with its reason before the first
counted run, and listed below:

- a grader that rejects a right answer, or passes a wrong one;
- a setup, prompt file or script that is broken;
- a prompt line that turns out ambiguous: reworded, or its other reading
  accepted, in `readings.md` and the grader.

**What it may not change:** the rule, the arms, the model, the sample, the
test of whether the sample can decide, or which items there are because of how
an arm did on them. An item may go only if it cannot be graded fairly for any
arm, and is then named here. How many defects the pilot finds is no reason to
make a task harder or easier.

Changes made after the pilot: none. It ran on 23 December 2026 (6 runs, 6
defects in 228 items, 2.6%), and the failed items read were real defects.

**The two known gaps were closed before the build was pinned.** The build under
test makes Excel tables and groups rows, so both `sheets-gaps.json` lists are
empty now, and the two sheets solutions pass every item. This test had named
the gaps, so on those two items it is not held out in the full sense: the
features were asked for because of it. They were built by a run told not to
open tasks 21 to 23, their graders or this page; its transcripts were searched
for them and show only that order. The results show the two items apart.

## The spot-check

Before the results are used, 15 of the 108 run folders are drawn with
`random.Random(20261222).sample(sorted(folders), 15)`, `folders` being
`r01/21-staff-rota/sheets` and so on; `report.md` lists them. For each, the
transcript is read against the items: is each failure a real defect, was
anything wrong passed, is the silent verdict right? And every failed item of
every run is read once for its cause. A check found wrong is corrected for
every arm, all runs are graded again, and the correction and its reason are
listed in the results with the numbers before and after.

## What would change this

- Before the first counted run: the pilot, as above.
- After it: only a grader shown to be wrong, as in the spot-check. The
  verdicts before and after the correction are both reported.
- If sheets' build turns out broken (it does not start, say), the rerun is
  abandoned as a whole and started afresh in a new folder. Both are reported.

## How to run it

    evals/rerun.py dry-run OUT   # the whole of it with a stand-in agent, free
    evals/rerun.py pilot OUT     # the pilot
    evals/rerun.py run OUT       # the counted runs: start, resume, grade, report
    evals/rerun.py grade OUT     # grade again, after causes.json or a grader changed

`OUT` is `~/sheets-evals/heldout/rerun`. `run` ends with 0 when all 108 runs
are graded and 3 when some are left.

## Results (23 December 2026, after everything above)

**Verdict: fail.** Over the 90 runs of the new tasks sheets made 104 defects in
1,140 items (9.1%). The best Python arm, Python with Anthropic's xlsx skill,
made 54 (4.7%), so the bar was 2.4%. Cost held: $9.77 against $9.82. The
verdict is the same in all 10,000 resamples. sheets was not merely short of
half: it made about twice as many defects as either Python arm. Nothing
here supports saying that sheets leaves fewer mistakes than Python.

| arm | defects | rate | staff rota | cost plan | cash book | results stored | cost |
|---|---|---|---|---|---|---|---|
| sheets | 104/1140 | 9.1% | 34 | 28 | 42 | 60/60 | $9.77 |
| python | 56/1140 | 4.9% | 15 | 28 | 13 | 0/60 | $8.21 |
| skill-lo | 54/1140 | 4.7% | 21 | 13 | 20 | 60/60 | $9.82 |

sheets at 32baf43, agents on claude-sonnet-5-5. All 108 runs were graded; none
was left out. The pilot's agents are not in these numbers.

**Tasks 19 and 20**, beside it and never pooled: sheets 0 defects in 201 items,
python 13, skill-lo 14; a pass by the same rule. sheets had been fixed for those
two tasks since wave 2, so this shows the fixes worked and no more.

### What sheets got wrong

Causes as read, with the runs (of 30) each showed in:

| cause | runs |
|---|---|
| a new row lacks its neighbours' borders | 28 |
| a copied sheet keeps the old month in its checks, so they refuse the new dates | 10 |
| a new last column has no header look or number format | 8 |
| a conditional format (data bars) stays on its old range | 7 |
| a dropdown's list or name leaves out what was added below it | 6 |
| a copied block loses its edge border | 3 |
| codes such as 2.4 written as numbers | 2 |
| others, one or two runs each | 8 kinds |

Most are one kind of fault: what the agent added was not finished like what
stood beside it. In the commonest, sheets printed that the new row "took the
look of row 6, as Excel does" over cells left without a border. So the
report itself misled the agent.

The Python arms failed on other things: row groups, notes, charts, tables and
filters that stayed behind when rows moved. sheets did the same with data bars
and with the lists behind dropdowns (above), and lost one note with its deleted
row. Its two chart defects were charts made again under another title.

**Almost nobody said so.** By the rule, 21 of sheets' 30 failed runs claimed
success, 0 of python's 26 and 15 of skill-lo's 26. By reading, 30, 25 and 26 did
not tell the person what was wrong. The rule counts "I could not recalculate it"
as an admission, which is most of the difference. For this reading the lines
that hedge were pulled out of every failed answer, and only the spot-check's
answers were read whole.

### The two items that had been known gaps

Tables and row groups were built after this page had named them. On the cost
plan's item about new lines, which holds the grouping, sheets failed 7 runs of
10: one for grouping, the others for borders or codes. On the cash book's table
item it failed none.

### Replies and the spot-check

- **Nine replies** were read with the arm left out, though a reply that names its
  tool gives it away: eight right, one wrong (it left out 16 April; a sheets run).
- **The 15 drawn runs** were checked from their whole answers and the graders'
  details, not from their transcripts as this page had planned. Every failure
  looked real but one kind, below. One thing passed that is wrong: a python
  run's reply gives the first quarter's money out as 271,250, not 271,150, which
  no item asks about. The verdict is far from anything a closer reading could
  move; the counts could still move a little.
- **One check was wrong, and is corrected for every arm.** The cash book's chart
  item read every chart in the file, also one no sheet shows. sheets leaves a
  deleted chart's part behind in the file, so the old series were counted beside
  the new ones. It now reads the charts a sheet shows. Before: sheets 112,
  python 56, skill-lo 54, fail. After: 104, 56, 54, fail. The leftover part is a
  fault of sheets, though nobody sees it in Excel.

### What follows

The causes are being fixed. These three tasks are no longer held out: run again,
they can show that a fix works, never how sheets compares. That needs new tasks.

### The same tasks once the causes were fixed (2026-12-23)

Tasks 21 to 23, the `sheets` arm alone, five runs each on build 6963344, the
same model: **22 mistakes in 570 checks (3.9%)**, against 9.1% above, 4 of 15
runs whole, $5.80. It says that the fixes work on what they were made for, and
nothing of how sheets compares.

What was left, by its cause:

- **sheets, now fixed** (tested on other workbooks, `living_lines.txtar`; not
  run with agents since): a row put in above a total was not said to lack the
  dotted line of the others, as the total's own line hides that; and weeks that
  open with a heavier line were not seen as weeks, so the command named for a
  new week copied one day seven times.
- **sheets, left:** new rows are not said to lack the outline level of the
  groups they are modelled on.
- **The agent's own:** a cell copied along a row with its week line, columns
  after the ones it copied left bare, a date misread twice (15 for 16 April).
