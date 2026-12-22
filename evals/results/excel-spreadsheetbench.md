# SpreadsheetBench graded by Excel (2026-12-22)

Eval C ([wave2-check.md](wave2-check.md)) graded its runs after LibreOffice
recalculated them. Here Excel does it: the same 270 workbooks (90 tasks, three
arms), stored since 2026-11, the same grader. No agent ran again.

- **Excel:** for the web 16.0.20813.42305, en-US, through Microsoft Graph;
  desktop Excel for Mac 16.118 (build 1214), en-US with region Sweden, for the
  two workbooks whose grade changed.
- **How:** `scripts/oracle.sh fetch`, then `evals/excel_grade.py`: Excel's values
  go into the answer cells with the run's own number formats, and `ssb.py`'s
  grader judges them. 2,439 calls, 6 min 46 s.
- **Control:** all 90 golden files pass when Excel recalculates them.

## Verdict

**C's verdict stands.** Under Excel, python+check passes 78 of 90 and
python-hint 71: check is not worse, which is what Max's rule asked, and is
better (10 tasks only it passes against 3, p = 0.046, one-sided exact McNemar;
11 against 3, p = 0.029, under LibreOffice). The other
half of the verdict, on stored values, 75 to 15, involves no recalculation and
is untouched.

| Arm | LibreOffice | Excel | Grades changed |
|---|---|---|---|
| python | 68/90 | 68/90 | 0 |
| python-hint | 70/90 | **71/90** | 1 |
| **python+check** | **78/90** | **78/90** | 0 |

| Pair, Excel recalculating | both | first only | second only | neither | p |
|---|---|---|---|---|---|
| **python+check vs python-hint** | 68 | 10 | 3 | 9 | **0.046** |
| python+check vs python | 68 | 10 | 0 | 12 | 0.00098 |

## What changed

- **52532 / python-hint: fail → pass.** `SUBTOTAL(4,OFFSET(…,COLUMN(B3:G3)-…))`
  gives one maximum per column in Excel. LibreOffice gave 14 where Excel gives 2,
  the right answer. Both Excels agree.
- **45896 / python-hint: pass, but only just.** Excel for the web gave no answer
  in 25 s, twice over; `excel_grade.py` alone therefore counts it failed (70 of
  90, and p = 0.019). Desktop Excel opened it after 197 s, and its answers equal
  the golden file's, so it is counted as passed here. Its 27 array formulas read
  whole columns (`IF(A2=ZORD!A:A,TEXT(ZORD!C:C,…))`), a million rows each. A
  person would call that workbook broken; the benchmark does not.

LibreOffice is thus a fair grader for this benchmark: 269 of 270 grades are
Excel's.

Raw: `~/sheets-evals/excel/evalc/` (`answers/`, `grades.json`, `grade.log`,
`desktop/`).
