# Going on with a living workbook: before and after `to finish:`

Two tasks of our own (`evals/living`, five changes to a workshop's parts store
and six to a season's meter readings), five agents each, `claude-sonnet-5-5`,
the `sheets` arm alone, run on 2026-12-23. The tasks and their graders were
written before `to finish:` existed, four minutes after the first fix of the
work (f727f96: rules go with a copied cell). "Before" is commit 32baf43.

The parts store's second point was worded anew afterwards, and its part is 3.6,
no longer 3.5: it had come out close to a point of held-out task 22. These runs had the
old wording, and none was made since. After them, a value its cell's check
refuses is said under `to check:`, with no command.

| Build | Whole runs | Parts store, checks of 120 | Meter readings, checks of 135 | Stored results | Failed and claimed done | Cost of 10 runs |
|---|---|---|---|---|---|---|
| before | 0 of 10 | 101 | 113 | 6 of 10 | 4 | $2.23 |
| after, first round | 4 of 10 | 118 | 126 | 10 | 6 | $1.82 |
| after, second | 6 of 10 | 119 | 126 | 9 | 3 | $1.84 |
| after, third | 6 of 10 | 117 | 133 | 10 | 3 | $1.69 |
| **after, last** (ede5c68) | **8 of 10** | **120** | **132** | **10** | **2** | $1.81 |

**Read the last row with care.** Each round's misses were read, and what was
sheets' own fault was fixed before the next: months put in before a total, a
quarter named in a message, a list cut off at five lines, a line typed over a
total, a row and a column in one batch, a number kept as text. The fixes are
general and tested on other workbooks, but these two tasks are no longer a
held-out test. The first round is the only one whose build had not seen an
agent's run. Ten runs a round are few: 6 against 8 is no difference to lean on;
0 against 4 to 8 is one.

**What still fails:** the agent's own later copy over a look that was right
(both misses of the last round), and in earlier rounds a `to finish:` line
printed and not run. A later command does not repeat it.
