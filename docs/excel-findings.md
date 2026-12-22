# What Excel does that sheets does not

Measured on 2026-12-22 with the Excel oracle ([excel-oracle.md](excel-oracle.md)
says how to run it again). This page lists every difference found, by harm,
with a formula or a command that shows it and a package that would fix it.
The tests hold sheets to Excel's answers, with today's differences listed by
the names on this page. **Six of the edit bugs were fixed the same day** (the
bugs run, on main): both Excels open what sheets saves for each now, with
every cell as Excel has it but one, a table header (part 2). **The formulas were
fixed the same day too** (the engine run, part 3): of 42 causes, two stay, both
on purpose.

| Asked | Excel answered | sheets agrees | sheets says unknown | differs |
|---|---|---|---|---|
| **8,295 formulas**, all 247 functions the engine has | desktop, and the web | 8,034 (96.9%) | 244 (2.9%) | **17 (0.2%)**, 2 causes, documented in part 3 |
| the first 2,708 of them, before the engine run | | 2,336 (86.3%) | 79 (2.9%) | 293 (10.8%), 42 causes |
| **400 SpreadsheetBench workbooks**, 41,269 formulas | the web | 40,768 (98.8%; one of them close) | 394 (1.0%) | **6**, in one workbook, where desktop Excel agrees with sheets |
| the same, before the engine run | | 40,047 (97.0%) | 1,097 (2.7%) | 24: 18 from one cause, `blank-in-arrays`, and those 6 |
| **31 files of the check pack** | desktop, and the web | every formula Excel computed, but one unknown | 1 | **2 files Excel calls corrupt** |
| **14 known edit bugs** | desktop | – | – | **13 are bugs, 1 is not**; 6 of the 13 are fixed |

(The corpus's other 101 formulas read the clock or random numbers.) The listed
formulas are chosen to be hard: limits, blanks, errors, odd arguments. The
corpus is what people write: there sheets is wrong in no workbook of 400.

- **Sources.** Desktop: Excel for Mac 16.118 (build 1214), macOS language
  en-US, region Sweden, with `.` and `,` as separators and `$`. Web: Excel for
  the web 16.0.20813.42305, en-US, through Microsoft Graph. **Desktop is the
  specification where the two differ** (Max, 2026-12-22); this one is a Mac's,
  and no Windows Excel was asked.
- **Same** means: errors as errors, text to the letter, every cell of a spill,
  numbers at the 15 digits Excel shows. Numbers within 1 part in 10^12 count as
  close.
- **To try a formula below** (some read the lists' data, sheet D), from the
  repo's root:

      scripts/oracle.sh book /tmp/f.xlsx
      sheets set /tmp/f.xlsx 'D!Z1' '=AVERAGE(,4)'

## 1. Files Excel calls corrupt

The worst kind: a person cannot open what sheets saved without a repair. Two are
left, and both Excels refuse each.

| Finding | Shows it | Excel |
|---|---|---|
| **stored-spill-error** | `sheets set f.xlsx 'D!Z1' '=D!A1:A3*2' 'D!Z2' x` (any `#SPILL!` or `#CALC!` sheets stores; two arrays whose results meet; pack files 20 and 20b) | refuses. Excel itself stores `#VALUE!` in the cell, with the real error in rich value metadata. The same file with `#VALUE!`, or with no value, opens; with Excel's metadata behind a stored `#SPILL!` it does not The fix must also let the next edit read back the error it stored: today it calls it wrong ("the sheets calculator gets 1 where Excel stored #SPILL!") and leaves what reads that cell without a result (fuzzer, structure seed 1150002) |
| **unloadable-formula** | `sheets set f.xlsx 'D!Z1' '=1E308*10'`; also `=SUMIF(A2:A3,"East",)` and `=SORTBY(B2:B3,A2:A3,,B2:B3)` | refuses the whole workbook. sheets stores them without a word, and `check` does not name them. Excel takes no number above 9.99E+307 in a formula, and no empty third argument in these two or AVERAGEIF. Asked by AppleScript to enter each of the three, Excel leaves the cell as it was |

**What Excel takes** was asked piece by piece, and both Excels agree
(`scripts/oracle/excel/refusals.go`; `scripts/oracle.sh refusals` asks again).
A cell may store the seven old errors, `#GETTING_DATA` and `#BUSY!`; it refuses
a file for `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#CONNECT!`,
`#UNKNOWN!`, `#PYTHON!`, `#EXTERNAL!`, `#TIMEOUT!` and any word that is no error.
The tests hold every finding of this part: `TestExcelEdits` refuses a file with
one of these in it, as Excel does. It knows what Excel was seen to refuse, not
all it would.

And one that reads wrong, the other way: sheets shows the `#SPILL!` and
`#CALC!` Excel stores as `#VALUE!` (**read-spill-error**), since it does not read
that metadata (`TestReadsWhatExcelSaved`).

**Fixed on main, and opened by both Excels since:** **sheet-copy-note** (the
copy's comments part was written empty), **table-header-control** (U+0001 stood
bare in the table's part; `_x0001_`, as sheets writes it now, opens and is kept)
and **stream-note-prefix** (a prefix left undeclared, which only the web
refused).

**Proposed package: "Excel opens everything sheets saves".** The three left, and
first. `scripts/oracle.sh desktop` on the pack, and on a file made by each
command above, proves it.

## 2. Edits

The 14 bugs `internal/fuzz/known.txt` named, each with the smallest edit that
shows it and what desktop Excel did with the same edit
(`internal/cli/testdata/excel-edits/`: the edit in `cases/`, Excel's result
beside it; `TestExcelEdits` holds both editors to it). **Expected** is Excel's
result, so it is what a fix should give.

| Bug | The edit | Expected (Excel) | sheets today |
|---|---|---|---|
| **escape** | type `_x005F_x0041_` | the cell holds that text, and formulas read it so | **fixed**; stored `_x005FA` |
| **sort-editors** | sort beside a formula with no stored result | the formula is computed | **fixed**; the full editor left it without one |
| **map-order** | paste over a dynamic array and its results | every cell pasted is there | **fixed**; cells went missing at random |
| map-order-meet | two arrays whose results meet | the later one is `#SPILL!`, alone | **the cells are right now**, but `#SPILL!` is stored as it is: a file Excel refuses (**stored-spill-error**, part 1) |
| **script-legacy-dynamic** | a script deletes and inserts a column beside a Ctrl+Shift+Enter array | it stays a legacy array | becomes a dynamic array, both editors |
| **table-header-control** | type U+0001 into a table's header | U+FFFD in its place, in the cell, the table and the formulas (in a plain cell Excel keeps U+0001) | **fixed**: a file Excel opens, where it was corrupt. sheets keeps U+0001, and Excel keeps it when it opens the file: harmless |
| **spill-overwrites** | type text, or a formula, into a dynamic array's results | what was typed stays; the array shows `#SPILL!` and clears its other cells | the text stays but the array still spills around it, and takes the cell back when it is next computed; the formula is lost. To be fixed after **stored-spill-error**: the `#SPILL!` it would store makes a file Excel refuses |
| **insert-turns-dynamic** | insert rows above a plain formula typed where a dynamic array stood | it stays plain | the full editor makes it dynamic |
| **table-header-renamed** | replace a table's header by another column's name | the replaced header takes the name, the **other** column becomes `Price2` | **fixed**: the leftmost of the two keeps the name, the later one gets the number |
| **replace-loses-kind** | replace in a dynamic array whose references are `#REF!` | **a plain formula: sheets is right** | the same. Not a bug: drop it from the fuzzer's list |
| **full-keeps-array-metadata** | a plain formula where an array was | plain. Excel opens sheets' file, and stores the formula as plain itself: harmless | the full editor leaves the array's mark on the cell |
| **intersection-kept** | a script inserts a row above `=Data!B2:B3*2` | reads its new row: 2 | **fixed**: it kept the old row's 6 |
| **stream-note-prefix** | insert a row below a note | the note stays | **fixed** (part 1) |
| **sheet-copy-note** | copy a sheet with a note, edit the copy | both sheets have the note | **fixed** (part 1) |
| **spill-into-merge** | a dynamic array above a merged range | `#SPILL!`; the merge keeps its text | the merge's text is overwritten |

- **table-header-renamed:** Excel does rename the other column, so the
  fuzzer's reach rule takes that now, with that name only.
- **ref-range** (new): copied off the sheet's edge, a range becomes `#REF!` in
  Excel, and `#REF!:#REF!` in sheets.
- **What AppleScript could not show.** Every edit was made; none needed a
  person's hands. Two caveats: its `replace` goes through the old formula
  language unless told `using formula2`, which these use; and it does not
  trigger what typing does to the format of a new row.
- **What typing does below a plain range** was therefore measured by hand: Max
  typed in desktop Excel on 2026-12-22 (sections (c) and "The rest of it" of
  `~/sheets-evals/excel/desktop-edits/README.md`; no test holds it).
  - **The look:** a typed text or number takes the column's number format, font
    and fill, never its borders, below 3, 5 or 8 rows that look alike, and where
    four of the last five do. Below 2 rows, or where only every other one of the
    last five has it, it takes nothing.
  - **A typed formula** takes only the number format of the cell it reads.
  - **A formula column beside it** was filled down with 5 and 8 rows above, not
    with 2 or 3 (4 was not asked), whatever the look; and not when what was typed
    was a formula, below rows that all looked alike. With every other row
    formatted, a typed formula did fill it.

**Proposed package: "edits as Excel makes them".** The 5 left of the 13, with the fuzzer's
list and `excel-edits/known.txt` shrinking together.

## 3. Formulas

The first asking (2,708 formulas) found 293 differences of 42 causes. The engine
run of 2026-12-22 took them one by one and asked 5,587 more formulas: the engine
as it was got 2,131 of the 8,295 wrong. Every new case is in the lists, but
only those asked **blind**, before the engine was changed for them, measure
anything:

| Asked blind | Wrong at first asking |
|---|---|
| 191 ordinary formulas | 0 (8 unknown) |
| 169 hard ones, with only the core rules in | 24 |
| 2,040 made at random, functions, ranges and arrays within each other (`cases/blind.txt`), in five batches of 300 to 450 | 5, 5, 6, 2 and 2 |

**The random ones are the hard test,** and odder than what people write. The
engine that had none of the 191 wrong had 241 of them wrong, nearly all plain
formulas (next heading), so what looked finished was not. Each batch's mistakes
were fixed before the next was made. The last two had 4 wrong of 891: expect
about 1 in 200 of such formulas to be wrong still. **A fresh batch after every change to the engine** is the habit to keep;
its score belongs here. The other 3,187 were asked while the rules were being
worked out: they show what is held.

In the formulas, `~=` is a dynamic array and `=` a plain formula.

### Formulas that are no array formulas

What openpyxl and the like write, and what was typed in the Excel of old. There
a range where one value is wanted is the cell beside the formula, and which
places want one is a rule of its own for a dozen functions. `plain.go` states
them all with cases. The ones that bite:

- `=SUMPRODUCT(MAX(LEN(E1:E8)))` is `#VALUE!`, though `=SUMPRODUCT(LEN(E1:E8))`
  and `=SUMPRODUCT(MAX(A1:A8*2))` work: a function that takes a reference ends
  what SUMPRODUCT gives the functions within it.
- `=SUMPRODUCT(IF(A1:A3>2,1,0))` is `#VALUE!`, and `=SUMPRODUCT(IFERROR(A1:A3,0))`
  is 0: what IF and IFERROR choose by is one value, wherever they stand.
- `=SUM(VLOOKUP({1;2;4},A1:G8,7,FALSE))` finds the 1 alone.
- An approximate MATCH, VLOOKUP or LOOKUP in a list out of order gives what
  Excel's search happens on, blanks and all (`approxIndex`; 453 lists asked, all
  as it has them).
- TAKE and DROP of a range give a range: `=COUNTIF(TAKE(A1:A8,3),">1")` counts.

### The rules, by cause

Each is written beside its code, with the cases that show it.

| Cause | What Excel does | Where |
|---|---|---|
| **blank-in-arrays** | A blank sorts last, is a value of its own in UNIQUE, matches only a blank in XLOOKUP and XMATCH, and stays blank through IFERROR of one value; IF, IFS, CHOOSE and SWITCH over an array make it 0 | `funcs_lookup.go`, `funcs.go` |
| **omitted-argument** | Three rules. Most functions: 0, FALSE or "" (`=AVERAGE(,4)` is 2). The newer ones, FIXED, ADDRESS and PRODUCT: the default. The ToolPak's required ones: #N/A. Where an array goes (SUMPRODUCT, CORREL, LOOKUP): #VALUE! | `rules.go`, `omitted` |
| **near-zero** | 0 only when + or - is the formula's last step, not in parentheses, and the result's binary exponent is 50 or more below the larger term's. SUM does it at its last addition | `eval.go`, `nearZero` |
| **collation** | By the language's rules, and Windows and the Mac differ: see part 5 | `textorder.go` |
| **mod** | The exact remainder of the binary numbers; #NUM! from a quotient of about 1.1259E+12 on | `funcs_math.go` |
| **digits** | A typed number is cut, not rounded, at 15 digits; a product, quotient or typed number below 2.2E-308 is 0. Many whole-number arguments take a number within 2^-22 below a whole one as that one (`=INDEX(A1:A8,2.9999999)`) | `parse.go`, `whole` |
| **number-to-text** | & and CONCAT write 15 digits out, up to 20 characters; & and CONCATENATE cut at 32,767, others are #VALUE! | `textunits.go` |
| **format-**…, **text-**… | TEXT by its own rules for sections, minus, fractions, commas and exponents. LEN, MID, FIND, SEARCH and REPLACE count UTF-16 units, LEFT and RIGHT characters | `numfmt.go`, `textunits.go` |
| **toolpak-arguments** | No TRUE, no text that is no number, and no range where one value goes: #VALUE!. An array works, and so does `+A1:A4` | `rules.go`, `apply` |
| **criteria-sizes**, **mode-argument** | Ranges of unequal size, and modes outside their list, are #VALUE! | `criteria.go`, `funcs_lookup.go` |
| **lookup-rules** | XLOOKUP and XMATCH search binary as a list of any order is searched: `=XMATCH(5,{2,4,5,4,5,7,8,9},0,2)` is 5. MATCH and VLOOKUP find text by its letters, XLOOKUP as `=` does (ß is ss) | `funcs_lookup.go`, `xfind` |
| **wildcard-tilde** | MATCH and SEARCH pass over a ~ that escapes nothing; COUNTIF does not | `criteria.go`, `dropTildes` |
| **date-**…, **time-rounding** | A moment is rounded to the second first, then split. No year from 10000 on (desktop; the web takes them) | `dates.go` |
| **name-crossing** | `=SUM(Nums D!A2:A3)`: the space is an operator. Taking it out gave 0, in the fast path for plain sums | `internal/xlsx/stream_calc.go` |
| the rest | root-of-negative, rank-ties, array-shape, array-constants, errors-in-arrays, pairs-with-text, quantile-bounds, integer-limits, trig-limits, finance-rules, range-to-one-value, indirect-r1c1, criteria-blank, crash: as Excel has them | the cases |

### What stays different, on purpose

Every line of `internal/engine/testdata/excel/known.txt` is one of these.

| Finding | Cases | What differs | Formula | Excel | sheets |
|---|---|---|---|---|---|
| **finance-iteration** | 12 | IRR, XIRR and RATE stop iterating at another point: they differ from the 8th to the 13th digit, or by less than 1E-9 around 0 | `=IRR(D!I1:I8)` | `0.14060710295927348` | `0.14060710296616877` |
| **mac-characters** | 5 | CHAR and CODE above 127 use the Mac's own character set on a Mac. sheets answers as Excel for the web does, which runs on Windows | `=CHAR(128)` | `"Ä"` | `"€"` |

## 4. What sheets says is unknown

244 of the 8,295 cases, and 394 formulas of the corpus (it was 1,097).

| Corpus formulas | Why | Why it stays |
|---|---|---|
| 195 | TEXT with month or day names, and what reads them (5 workbooks) | in the language Excel is set to, which the file does not say |
| 140 | text read as a number or a date, or compared with one (`"1,200"`, `"5/3/2020"`) | likewise |
| 42 | one workbook (48588) whose formulas read their own column through INDEX | sheets sees a circle, and Excel calculates it: it follows only the cells it comes to read. Its exact rule was not asked, so sheets does not guess it |
| 11 | FILTERXML (8), and a formula sheets cannot read (3) | not built |
| 2 | cells of another workbook the file keeps no values of | not blank as far as sheets can tell |
| 4 | SUBTOTAL over hidden rows, in a large file | the streaming reader does not see which rows are hidden |

**What was answered.** The 24 wrong ones aside, 703 unknown formulas became known:

- **485 read another workbook,** or a formula that does. Excel keeps in the file the
  values it last read there, and answers from them with that workbook closed; so
  does sheets now. All 485 agree with Excel's recalculation and with the result
  that was stored.
- **197 read a table of a closed workbook** (56786). Excel's recalculation gives
  `#REF!`, and sheets does too, but the file holds good numbers. So a stored
  result that reads another workbook is never replaced, nor called wrong, by
  `check --fix` or by an edit that does not touch the formula or what it reads
  (`internal/xlsx/external_test.go`, both editors). In a file that asks Excel to
  recalculate, it stays in the file and reads as unknown. **Take these as a class of
  their own:** no one gains from the `#REF!`; without them the unknowns fell
  from 1,097 to 591.
- **21** are a table's column in an array formula (13) and OFFSET with several
  offsets at once (8).

**In the case lists:** TEXT, VALUE, DATEVALUE and DOLLAR where the language
decides; text whose order the two systems do not share, where the result hangs on
it; half an emoji; the functions sheets lacks inside a formula; OFFSET with
several offsets at once, outside SUMIF, SUBTOTAL and the like; TRANSPOSE of an IF
or an IFERROR in a formula that is no array formula.

## 5. Excel for the web is not desktop Excel

67 of the 8,295 cases, and one workbook. Desktop's answer is the one the tests
use; the web's is beside it in the recorded files.

- **Text order** is the system's, so sheets works out both and answers where they
  agree. On Windows a hyphen or an apostrophe is passed over unless nothing else
  differs (`="co-op"<"coop"`: desktop TRUE, web FALSE). Symbols and some accents
  stand in another order (å before ä on the Mac). The Mac takes characters for
  those they stand for: ² for 2, № for No, ア for あ. A formula that meets such a
  pair is worked out in both orders, and is unknown only where the results differ.
- **Only an English Excel was asked.** Here `="Öl"<"Zebra"` is TRUE.
  A Swedish Excel may put å, ä and ö after z, as Swedish does, and sheets answers
  as the English one: a sorted list of Swedish names is worth a look there.
- **DATE with a year from 10000 on**, and months that bring it back: #NUM! on
  desktop, a date on the web.
- **CHAR and CODE above 127:** the Mac's own character set against Windows'
  (`=CHAR(128)`: `Ä` on this Mac, `€` on the web).
- **SIN, COS and TAN near π** (`=SIN(PI())`: 1.2246E-16 against 1.2251E-16).
- **`COLUMN(IF(…))`** in corpus workbook 1_42354: sheets and desktop agree.

These follow the machine, so another desktop may differ again. A Windows Excel
is worth asking once: what holds for Windows here is what the web says.

## 6. Smaller things

- **iso-ceiling:** lint says `ISO.CEILING is not an Excel function (#NAME? in
  Excel)`. Both Excels calculate it: `=ISO.CEILING(4.3)` is 5.
- **intl-prefix:** sheets writes `_xlfn.` before NETWORKDAYS.INTL and
  WORKDAY.INTL; Excel stores them without. Excel accepts both.
- **csv-wrap:** a cell with a line break, from a CSV through `fmt`, does not
  wrap (pack file 18): Excel shows one line.
- **The corpus's own files:** 1,377 formulas in 11 workbooks hold a result
  Excel does not give (1,031 of them a missing space at a text's end). A stored
  result is no proof of what Excel says.
- **Heavy, not wrong:** one eval answer (45896, python-hint) reads whole columns
  inside 27 array formulas. Desktop Excel needs 197 s and six cores to open it,
  the web gives up, and sheets takes 0.2 s. `check` could warn about it.

## 7. SpreadsheetBench graded by Excel

[excel-spreadsheetbench.md](../evals/results/excel-spreadsheetbench.md): eval
C's 270 workbooks, recalculated by Excel instead of LibreOffice. **C's verdict
stands**: check passes 78 of 90 and the hint 71 (LibreOffice said 78 and 70;
p = 0.046, was 0.029). One
grade of 270 changes.

## 8. After the tenant is cancelled

Recorded, and needing no Excel again: the 8,295 answers, the 25 edits, the
corpus's 400 workbooks and the 270 of eval C (`~/sheets-evals/excel/`).

**Still needs Excel**, for as long as sheets changes:

- **Does a file sheets saves open?** No recording answers that for tomorrow's
  files. Run the pack through Excel before a release.
- **A new function, or a new case,** has no answer until it is asked.
- **What an edit does** that is not among the 25.
- **What was never asked:** Excel on Windows; another language or region (this
  Mac's shows `.` and `$`; TEXT, VALUE, DOLLAR and DATEVALUE depend on it).
- **What needs a click:** the pack's dialogs, hovers and refusals, listed in
  [excel-pack.md](../evals/results/excel-pack.md).

Desktop Excel answers the first three without Graph, but only while it is
licensed. One month's subscription refreshes everything:
[excel-oracle.md](excel-oracle.md).
