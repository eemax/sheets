# Roadmap

Where sheets stands and what comes next. Why it exists is in
[vision.md](vision.md); what we chose not to do yet is in
[deferred.md](deferred.md). What was done, package by package, is in git and
in the [releases](https://github.com/eemax/sheets/releases).

## Where it stands (2026-12-23)

**v0.1.0 is out.** It reads, computes, edits, formats, draws and checks Excel and CSV
files without Excel, and says what each change did.

- **Values:** of 9,486 recorded formulas over every function the engine has,
  95.6% are Excel's, 4.2% are said to be unknown and 0.2% differ, on purpose
  ([excel-findings.md](excel-findings.md)).
- **The newer functions,** GROUPBY, PIVOTBY, the LAMBDA family and REGEX among them,
  are computed: of 1,994 more formulas, none differs from desktop Excel and 193 are
  said to be unknown.
- **Edits** follow everything that names a cell
  ([what-follows.md](what-follows.md)), leave rows and columns looking as Excel leaves
  them, and end by naming what they left unfinished.
- **Filters hide rows, and series go on,** as desktop Excel has them: its answers are
  recorded, both editors and every edit under a filter are held to them, and what
  differs is listed ([excel-findings.md](excel-findings.md)).
- **Files** are held to what desktop Excel opens, on every save.
- **A workbook held open by a program:** the Go package `github.com/eemax/sheets` runs the
  commands on a workbook in memory, says where every cell went, and takes one change out of
  the middle of a history, or refuses and says why. There is no process of sheets' own.
  A large one shows its first rows while the rest is read, and what a filter or a sort
  would do is asked without doing it.
- **Against Python:** not shown to be better. In the last test on tasks it had not been
  prepared for, sheets made more mistakes than plain Python (9.1% against 4.9%),
  nearly all of one kind, which is fixed since; that is not a comparison
  ([heldout-claims.md](../evals/results/heldout-claims.md),
  [living-workbooks.md](../evals/results/living-workbooks.md)).

## Being built

- **Charts:** a house style, and one short command an agent gets right.

## Next

1. **`render` draws conditional formats,** from what the held workbook knows of them, so
   that an agent sees what a person will.
2. **Large workbooks:** what still loads the whole file (styles, columns, sheets) streams.
3. **A new comparison with Python,** on tasks nobody has seen, before any claim is made.

## Later

- **Expectations the workbook carries:** `sheets expect book.xlsx 'Summary!B5=SUM(Data!F:F)'`,
  kept as hidden names so that they follow every edit, and held by `check`.
- **`explain`:** a formula and each input with its value, to a depth.
- **Receipts on pull requests,** and `check` as a CI step. (`sheets diff` is git's diff
  driver already.)
- **Templates:** a workbook filled once per record.
- **An MCP mode** of four tools: look, change, check, render.

## How it is built

A build is one session with the whole intent, on a branch of its own, reviewed by
another that did not write it, and it lands when `portal check full` passes. What must be held by
tests, and how to ask Excel, is in [AGENTS.md](../AGENTS.md).

**Before a release:** run the check pack through desktop Excel
([excel-oracle.md](excel-oracle.md)), and claim nothing the results do not show.

## Running things

Data and raw output are in `~/sheets-evals`, never in a session's scratchpad.

- **The corpus:** SpreadsheetBench Verified, 400 tasks, in
  `~/sheets-evals/data/ssb/spreadsheetbench_verified_400` (15 MB, CC BY-SA 4.0, SHA-256
  `10ef893dd29cb13ab97143ea787e68cdc9574a13873ab9a54e50b31dc03fc949`, from
  https://huggingface.co/datasets/KAKA22/SpreadsheetBench).
- **The engine over it:**

      SHEETS_CALC_CORPUS=~/sheets-evals/data/ssb/spreadsheetbench_verified_400/spreadsheet go test ./internal/xlsx -run TestEngineCorpus -v -timeout 1h

  `SHEETS_CALC_CORPUS_FN=MATCH` lists one function; `SHEETS_CALC_CORPUS_SHOW=n` sets how
  many examples.
- **One formula in one workbook:**

      SHEETS_PROBE_FILE=book.xlsx SHEETS_PROBE_CELL=I3 SHEETS_PROBE='A1|SUM(B:B)' go test ./internal/xlsx -run TestEngineProbe -v

- **Two builds over real workbooks:** `scripts/compare-builds.py OLD NEW FOLDER`, after a
  change to an edit; `scripts/compare-output.py OLD NEW FOLDER`, after one to what is read,
  converted or drawn, or to CSV files.
- **What commands cost:** `scripts/measure.py --slow`, beside the run kept as `before`. Its
  files and runs are in `~/sheets-evals/quick`.
- **The evals:** [evals/README.md](../evals/README.md).
- **The fuzzer for longer:** [internal/fuzz/README.md](../internal/fuzz/README.md), Long
  mode.
