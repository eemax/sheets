# What the checks run

`scripts/check.sh fast` runs vet, plain tests and the single-processor
repeat. Go can reuse passing results. `full` runs uncached and adds both
the explicit stream setting and the race detector. The last lines give
the slowest tests (including time in subtests), elapsed time and the
number passed, counting subtests and repeats. A slow entry is information.

| Package (under internal unless shown) | What full adds to plain |
| --- | --- |
| `cmd/sheets` | Race, and `TestScripts` with `SHEETS_STREAM=always` passed to child commands. BothEditors and Held already set the editor explicitly. |
| `cli`, `xlsx` | Race, and explicit stream for `TestWholeAtOnce` and `TestStreamingByDefault`. |
| Root, `book`, `fuzz`, `instant`, `render`, `xlsxtest` | Race, including edits, reads and rendering. Tests that select editors already do so themselves. |
| `analyze`, `cache`, `claim`, `delim`, `diff`, `engine`, `fault`, `filter`, `formula`, `grid`, `input`, `lint`, `query`, `series`, `undo`, `words`, `scripts/oracle` and its `excel` package | Race. The editor setting cannot change these tests. |
| `compare`, `style`, `testwork`, `work`, `scripts/faults` | Built both ways. No tests of their own. |

The only production reader of the setting is `xlsx.StreamFrom`. Both an
unset variable and `always` give a threshold of zero. Repeating a test
that inherits it would run the same editor on the same input. The guard
checks both values. Revisit the stream list if a second reader appears or
the default changes. Keep tests that force both editors in plain and race.

## Adding tests

- The queue starts one job per available core with up to two Go threads
  per job. In the three longest packages, `SWEEPS` gives the expensive tests
  separate processes. A job for each package covers all other tests.
  Both ways count new tests automatically. Inside a package use
  `t.Parallel` for independent workbooks and pure calculations. Keep changes
  to environment, working directory, CLI save hooks, clocks and fault hooks
  serial. A parent can set up one environment for parallel children.
  The finish checks share a process only within a single workbook.
  Draw charts one at a time because the fonts are shared. Fuzz workers
  get separate processes and journals.
- Keep all race tests. Race can expose shared state even in code called by
  a serial test. Plain has the full data. `testwork.Size` shortens repeated
  parsing, CSV readback, batches, rules, cancellation and growth samples
  under race. Keep every
  command, the same scaling factor, and enough data to reach the same code.
- In `scripts/check.py`, add checks of speed, time budgets or memory to
  `TIMED`. These run after the other stages, one package at a time.
  Measure work with counts or processor time, and use elapsed time for
  real deadlines and blocking. Tests of answers can give the calculation
  ample time, as `noClock` does for the Excel fixtures.
- Add tests of work in pieces to `PIECES` and their package to the
  single-processor stage. The root, xlsx, filter and delim run those
  tests again with `GOMAXPROCS=1`.
