# What the checks run

`scripts/check.sh fast` runs vet, plain tests and the single-processor
repeat. Go can reuse passing results. `full` runs uncached and adds both
the explicit stream setting and a race run over every package. The last lines give
the slowest tests (including time in subtests), elapsed time and the
number passed, counting subtests and repeats. A slow entry is information.

| Package (under internal unless shown) | What full adds to plain |
| --- | --- |
| `cmd/sheets` | Race, and `TestScripts` with `SHEETS_STREAM=always` passed to child commands. BothEditors and Held already set the editor explicitly. |
| `cli`, `xlsx` | Race, and explicit stream for `TestWholeAtOnce` and `TestStreamingByDefault`. |
| Root, `book`, `fuzz`, `instant`, `render`, `xlsxtest` | Race, including edits, reads and rendering. Tests that select editors already do so themselves. |
| `analyze`, `cache`, `claim`, `delim`, `diff`, `engine`, `fault`, `filter`, `formula`, `grid`, `input`, `lint`, `query`, `series`, `testwork`, `undo`, `update`, `words`, `scripts/oracle` and its `excel` package, `scripts/release` | Race. The editor setting cannot change these tests. |
| `compare`, `style`, `work`, `scripts/faults` | Built both ways. No tests of their own. |

The only production reader of the setting is `xlsx.StreamFrom`. Both an
unset variable and `always` give a threshold of zero. Repeating a test
that inherits it would run the same editor on the same input. The guard
checks both values. Revisit the stream list if a second reader appears or
the default changes. Keep tests that force both editors in plain and race.

## Race coverage

Run **`~/portal/bin/portal check race` before a release and after changes to how
work is shared or run concurrently**. Portal grants the cores and records
the result under `race`. This runs vet and the complete detector
suite, uncached, including the isolated limit checks. It ignores the sample
seed. It includes every case the detector covered before rotation. Existing
detector-specific fixtures still apply, for example ExcelEdits' shorter list
of multi-sheet filter and series scenarios.

In `full`, plain runs in full first. The detector rotates the following
repeated cases. Replay with the printed `SHEETS_RACE_SEED=7 scripts/check.sh full`
(substitute the printed number). A manual replay leaves the automatic rotation
alone. Automatic checks share the sequence across linked worktrees in
`sheets-race` under Git's common directory. Overlapping runs reserve
different seeds. After a failure or interruption the checkout keeps its
seed until a pass there. Its next automatic run retries its oldest unlocked
seed first. Other checkouts can pick up that seed only once the original
checkout directory is gone.

`portal check full --at <commit>` uses the checkout it represents
(`PORTAL_CHECK_OWNER`) for both the sequence and retries. Ownership follows
the checkout across commits. If Git is unavailable, Portal's store holds
the sequence. A standalone source archive uses `.sheets-race` locally.

For unchanged inputs, 16 consecutive seeds cover every position.
Keep inputs ordered and apply the selector before random
draws, using the original case index.

| Rotating sweep | What stays on every turn |
| --- | --- |
| Scripts, ScriptsBothEditors, ExcelEdits | A script or scenario for every command in the sweep, including subcommands. Both editors run the same selection. |
| ThinAsFile | Every act family on each selected book, every command on a small grid, plus an array fixture. |
| Histories, BringEverySheet, FilterMatchesFull, SortMatchesFull | A simple grid plus rotating files, a table in both stream comparisons. |
| NotesParts, PartLooksTheSame | The two constructed packages, and both chart and plain rendering. |
| ColourStaysOnItsBar | All chart kinds and both editors. |

Concurrency checks including SharedAtOnce, held scripts, cancellation, faults
and FinishSafe keep their full detector workloads. No test function rotates
out. The new rotation only chooses cases within a sweep.

## Adding tests

- The queue starts one job per available core with up to two Go threads
  per job. In the three longest packages, `SWEEPS` gives the expensive tests
  separate processes. Three jobs each for cli and xlsx cover the rest
  by top-level name (A–E, F–P and everything else). New tests are
  included automatically. Inside a package use
  `t.Parallel` for independent workbooks and pure calculations. Keep changes
  to environment, working directory, CLI save hooks, clocks and fault hooks
  serial. A parent can set up one environment for parallel children.
  The finish checks share a process only within a single workbook.
  Draw charts one at a time because the fonts are shared. Fuzz workers
  get separate processes and journals.
- Keep all race tests. Race can expose shared state even in code called by
  a serial test. Plain has the full data. `testwork.Size` shortens repeated
  parsing, CSV readback, batches, rules and growth samples
  in the everyday race run. The complete detector uses full sizes. Keep every
  command, the same scaling factor, and enough data to reach the same code.
- In `scripts/check.py`, add checks of speed, time budgets or memory to
  `TIMED`. These run after the other stages, one package at a time.
  Measure work with counts or processor time, and use elapsed time for
  real deadlines and blocking. Tests of answers can give the calculation
  ample time, as `noClock` does for the Excel fixtures.
- Add tests of work in pieces to `PIECES` and their package to the
  single-processor stage. The root, xlsx, filter and delim run those
  tests again with `GOMAXPROCS=1`.
