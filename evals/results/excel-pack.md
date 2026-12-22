# The Excel check pack, opened by Excel (2026-12-22)

`scripts/excel-check.sh`'s 31 workbooks, built from this branch and opened by
both Excels, against the pack's CHECKLIST.md. Desktop Excel for Mac 16.118 (build
1214), en-US with region Sweden; Excel for the web 16.0.20813.42305, en-US.

- **All 31 open without a repair, in both Excels.** On the first run 20 and 20b
  did not: each stored a `#SPILL!` as it was (**stored-spill-error** in
  [excel-findings.md](../../docs/excel-findings.md)). Fixed, the pack was built
  and opened again the same day, with four files of the newer errors, two from
  each editor: 35 of 35 open, and every formula is Excel's own answer but the one
  below.
- **Controls:** a good workbook opened and one with overlapping merges was
  refused, before and after the pack.
- **Values:** Excel's answer to every formula is sheets' own, but for one sheets
  calls unknown (a LET in 03).
- **The Mac asked nothing of anyone:** Excel's alerts were off, so a file it would
  offer to repair is refused instead.

- **Again on 2026-12-23,** in desktop Excel only, built after `to finish:`: the
  31 and five workbooks edited with the new commands all open, and every formula
  is Excel's own answer but the LET in 03, still unknown to sheets. One item had aged: 25's `=B:B*2` is stored as typed
  since whole columns are computed, and Excel gives an error for it, as sheets
  warns. The item now has `=@B:B*2`.

## What facts settle

Read from the files desktop Excel saved (`evals/excel_pack.py`, which lists each
fact):

| File | Excel | Facts | Failed |
|---|---|---|---|
| 01-house-style | opened | 4 of 4 |  |
| 02-finance | opened | 1 of 1 |  |
| 03-modern-formulas | opened | 6 of 6 |  |
| 04-structure | opened | 8 of 8 |  |
| 05-restyled | opened | 3 of 3 |  |
| 06-excel-table | opened | 2 of 2 |  |
| 07-charts | opened | 1 of 1 |  |
| 08-two-row-header | opened | 1 of 1 |  |
| 09-excel-table-edits | opened | 6 of 6 |  |
| 10-query-into | opened | 1 of 1 |  |
| 11-styling | opened | 7 of 7 |  |
| 12-conditional | opened | 1 of 1 |  |
| 13-validation | opened | 2 of 2 |  |
| 14-moved | opened | 2 of 2 |  |
| 15-sorted | opened | 5 of 5 |  |
| 15b-sorted-table | opened | 2 of 2 |  |
| 16-copy-move | opened | 5 of 5 |  |
| 17-notes | opened | 1 of 1 |  |
| 17b-thread | opened | 2 of 2 |  |
| 18-from-csv | opened | 2 of 3 | the two-line comment wraps: [None], not [True] |
| 19-rules | opened | 5 of 5 |  |
| 20-dynamic-arrays | opened | – |  |
| 20b-dynamic-arrays-streamed | opened | – |  |
| 20c-spill-on-new-sheet | opened | 2 of 2 |  |
| 21-spill-refs | opened | 4 of 4 |  |
| 22-shared-sort | opened | 5 of 5 |  |
| 22b-shared-sort-streamed | opened | 5 of 5 |  |
| 23-script | opened | 5 of 5 |  |
| 24-unprefixed-as-is | opened | 1 of 1 |  |
| 24b-unprefixed-reentered | opened | 1 of 1 |  |
| 25-array-formulas | opened | 5 of 5 |  |

126 facts pass and 1 fails, opening each file counted as one.

**Typed by script** (a value set or a formula entered again, then read back;
`pack/typed.sh`): 20c, 21, 25 and 24 do exactly what the checklist says when a
source cell changes or the formula is entered again; 09's Total Row unticks and
ticks again with its sum. All pass.

## What the eye settles

Each file's PDF, as desktop Excel prints it, looked at against the checklist.

| Files | Judged |
|---|---|
| 01, 02, 03, 05, 06, 08, 09, 10, 11, 15, 15b, 16, 17, 19, 20c, 21, 22, 22b, 24, 24b, 25 | **pass** |
| 04, 07 | **pass.** 07's scatter prints its markers out of place on the Mac; Excel for the web draws them right (`pack/charts.png`), so it is the Mac's PDF |
| 12, 14 | **pass.** The data bars' axis is red in 12's print and black in 14's; both files say red |
| 13, 17b | **pass** for what prints; the rules and the thread are facts above |
| 18 | **fail:** the two-line comment shows on one line (**csv-wrap**) |
| 20, 20b | **pass:** J2 is `#SPILL!`, and the other arrays spill |
| 23 | **the checklist is wrong here:** Summary!B3 shows 2026-07-01, not ########; this Mac's column is just wide enough |

## Not checked

They need a person's hand on the screen, which this run kept off:

- **Dialogs and buttons:** sorting with a filter button (01), the Table Design tab
  (04, 06), Manage Rules (12, 19), the dropdowns opening (04, 13, 16, 19).
- **Refusals while typing** (13, 19): a script's value skips data validation.
- **Hovering and clicking:** notes, links, the thread's pane (15, 16, 17, 17b),
  greyed spill formulas and the blue border (03, 20c), green triangles and the
  status bar's sum (22).

Formula bars are settled by the saved formula: no `@`, no braces.

Raw: `~/sheets-evals/excel/pack/`: `files/` (with CHECKLIST.md), `desktop/` (a
`.pdf` and a `.saved.xlsx` of each, `report.json`, contact sheets), `web/`,
`variants/` (the proof about 20), `typed.txt`.
