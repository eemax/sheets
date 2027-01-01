# What Excel does that sheets does not

Measured on 2026-12-22 with the Excel oracle ([excel-oracle.md](excel-oracle.md)
says how to run it again). This page lists every difference found, by harm,
with a formula or a command that shows it and a package that would fix it.
The tests hold sheets to Excel's answers, with today's differences listed by
the names on this page. **Fixed the same day:** the edit bugs (part 2),
everything known that made Excel call a file corrupt (part 1), and the formulas
(part 3): of 42 causes, two stay, both on purpose.

| Asked | Excel answered | sheets agrees | sheets says unknown | differs |
|---|---|---|---|---|
| **9,486 formulas**, all 247 functions the engine has | desktop, and the web | 9,073 (95.6%) | 393 (4.2%) | **20 (0.2%)**, 2 causes, documented in part 3 |
| the first 2,708 of them, before the engine run | | 2,336 (86.3%) | 79 (2.9%) | 293 (10.8%), 42 causes |
| **9,415 of them typed** with `set`, in both editors | desktop | 8,984 as Excel, kept the same way too | 404 | 27: those 20, 6 whose result hangs on the row they stand in, and one last digit |
| **400 SpreadsheetBench workbooks**, 41,269 formulas | the web | 40,772 (98.8%; one of them close) | 390 (0.9%) | **6**, in one workbook, where desktop Excel agrees with sheets |
| the same, before the engine run | | 40,047 (97.0%) | 1,097 (2.7%) | 24: 18 from one cause, `blank-in-arrays`, and those 6 |
| **31 files of the check pack** | desktop, and the web | every formula Excel computed, but one unknown | 1 | 2 files Excel called corrupt, which it opens now |
| **14 known edit bugs** | desktop | – | – | **13 are bugs, 1 is not**; all 13 are fixed |

(The corpus's other 101 formulas read the clock or random numbers.) (The table is of 2026-12-22.
The newer functions came the day after, with 1,994 formulas more, and 141 over
ARRAYTOTEXT and EXPAND, which sheets lacks: part 3.) The listed
formulas are chosen to be hard: limits, blanks, errors, odd arguments. The
corpus is what people write: there sheets is wrong in no workbook of 400.

- **Sources.** Desktop: Excel for Mac 16.118 (build 1214), macOS language
  en-US, region Sweden, with `.` and `,` as separators and `$`. Web: Excel for
  the web 16.0.20813.42305, en-US, through Microsoft Graph. **Desktop is the
  specification where the two differ** (2026-12-22); this one is a Mac's,
  and no Windows Excel was asked.
- **Same** means: errors as errors, text to the letter, every cell of a spill,
  numbers at the 15 digits Excel shows. Numbers within 1 part in 10^12 count as
  close.
- **To try a formula below** (some read the lists' data, sheet D), from the
  repo's root:

      scripts/oracle.sh book /tmp/f.xlsx
      sheets set /tmp/f.xlsx 'D!Z1' '=AVERAGE(,4)'

## 1. Files Excel calls corrupt

The worst kind: a person cannot open what sheets saved without a repair. **None
is known to be left** (2026-12-22): every save passes a guard
(`internal/xlsx/opens.go`) that looks through the file for everything below,
and `check` names the same in another program's file (`will-not-open`).

| Finding | It was | Now |
|---|---|---|
| **stored-spill-error** | `#SPILL!`, `#CALC!` and the other newer errors stored as they are | **fixed**: stored as Excel stores them, `#VALUE!` in the cell and the error beside it in rich value metadata. `check --fix` does it to a file another program wrote |
| **read-spill-error** | the `#SPILL!` and `#CALC!` Excel saved read as `#VALUE!` | **fixed**: read as what they are, by every command and by the formulas over them (`=ERROR.TYPE(D2)` is 9). `=D2` over a blocked array gave the array's first value, and gives `#SPILL!` now |
| **unloadable-formula** | formulas Excel does not load, stored without a word | **fixed**: refused as they are typed, with the reason: `ROUND takes 2 arguments, not 1` |
| **trimmed-as-typed** (new) | a dropdown over `=D!$A$2:.$A$9` was stored as typed: desktop Excel calls the file damaged (2026-12-23) | **fixed**: stored as `_xlfn._TRO_TRAILING(D!$A$2:$A$9)`, and `check` names it in a file that has it |
| **stale-calc-chain** (new) | every workbook with formulas that Excel saved lists the cells holding them (`calcChain`). A streamed `set` over a formula, or a row inserted or deleted, kept the old list: "corrupt", on 4 of 4 real files of that kind | **fixed**: an edit leaves the list out, in both editors, and Excel makes it again (`TestCalcChain`). Not seen before because openpyxl and XlsxWriter write no list; half the fuzzer's files hold one now |
| **a silent loss** (new) | `sheets set f.xlsx D2 5` over a `#SPILL!` Excel itself had saved: the command said `D2 ← 5`, and the file kept the old formula | **fixed**, in both editors, for `set`, `write`, `clear`, `copy`, `move`, `replace` and a row deleted (`excel-edits/spill-error-*`, `TestOverExcelsSpill`). The library keeps a cell's formula when the cell has value metadata |

**What Excel refuses a file for,** as far as it was asked:

- **An error stored as it is** other than the seven old ones, `#GETTING_DATA`
  and `#BUSY!`. In the metadata, Excel shows type 8 as `#SPILL!`, 9 `#CONNECT!`,
  10 `#BLOCKED!`, 11 `#UNKNOWN!`, 12 `#FIELD!`, 13 `#CALC!` and 19 `#TIMEOUT!`.
  It shows 14 as `#CALC!` and 18 as `#UNKNOWN!` too, and refuses 7 and 17: a
  cell with one of those keeps Excel's own metadata, and reads as the `#VALUE!`
  stored. `#PYTHON!` was not seen: sheets stores no value for it.
- **A formula it cannot load**, in a cell, a name, a conditional format or a
  validation:
  - a wrong count of arguments (`=ROUND(1)`, `=ABS(A1,A1)`);
  - a constant, an array, a calculation or a function's value where only cells
    go (`=COUNTIF(A1:A3*1,1)`, `=COUNTIF(INT(A1:A3),1)`; it takes `IF`, `INDEX`
    and the others that can give cells);
  - an empty argument in some places (`=SUMIF(A1:A3,1,)`);
  - two values with nothing between them, or an operator with nothing beside it
    (`=A1 1`, `=A1=>2`, `=SUM(A1:)`), a semicolon between
    arguments, a parenthesis not closed, `=$A$0`;
  - a number of 1E+308 or more, and an error newer than Excel's file format
    (`=IF(A1=#SPILL!,1,2)`);
  - an array constant with rows of two lengths, an empty place, or anything but
    constants; and calls 66 deep.

  4,558 formulas were typed into desktop Excel, function by function
  (`internal/formula/testdata/excel_loads.txt`), and some of each sort given to
  both Excels in a file (`scripts/oracle/excel/refusals.go`), where they take a
  little more. Only what was refused is refused: a function sheets does not know
  always passes.
- **The sheet itself:** rows or cells out of order or stored twice; merged cells
  that overlap; a style or a value metadata index the workbook does not have; a
  text above 32,767 characters; a boolean that is neither 0 nor 1; a number that
  is none (`NaN`); a table named like a cell.
- **Two lists of names** in the workbook (`<definedNames />`, as openpyxl leaves
  it empty, and another beside it; 2026-12-23).
- **The list of formula cells** (`calcChain`): one that names a cell with no
  formula and in no array's results, or a sheet that is not there, or is empty.
  One that is short, says a cell twice, or is missing is taken.
- **It opens** a name given twice, a merge of one cell, a name `T1`, a
  validation list above 255 characters, and stale value metadata on a number.

**Not refused, as Excel loads them:** a newer function without its `_xlfn.`
prefix (it shows `#NAME?`), whatever its arguments; a table there is not; and
what Excel does not let a person type and opens in a file: `=LET(x,1)`, a text
above 255 characters, calls 64 and 65 deep, and a `LAMBDA` whose name is also a
function's (`=LET(rate,LAMBDA(x,x*2),rate(5))`): the name is the workbook's own
and takes what its `LAMBDA` takes.

**What it opens, to the last one:** 65 functions in one another (66 not), any number of
plain parentheses (200 tried), a text of 4,095 characters in a formula (4,096 not), 255
arguments (256 not), 8,192 characters after the `=` (8,193 not). What nobody could type
(65 functions deep, a text of 256) is refused as it is typed, and is `over-limit` in a file;
what it would not open is `will-not-open`.

**A rule that names a sheet there is none of** opens too, in a conditional format and in a
validation, and says `Dat!#REF!` once Excel has saved it. `lint` and `check` name it, and `cond`,
`validate` and `name` refuse it as it is typed.

**The end of a sheet:** a row put in pushes a look, a height or a group on row 1,048,576 off
the end, and is refused only where something stands there; columns the same at XFD. A pane frozen above
the last row, or left of the last column, stays there.

**How the file is packed counts too:** a workbook with a part whose zip entry says it needs
version 0 or 1 to unpack is "a problem with some content" to desktop Excel; 10 and 20 open.
sheets wrote 0 where it copied a part packed already: **fixed**, `check` finds such a file
and any change to it mends it.

**Not asked, and let by:** more than one argument above what a function takes
(`=ABS(A1,A1)` is refused, `=ABS(A1,A1,A1)` passes: the 419 functions marked
`+` in `internal/formula/excel_calls.txt`); what stands in the ninth argument
and later.

`scripts/oracle/excel/refusals.go` keeps what both Excels were asked
(`scripts/oracle.sh refusals` asks again). It holds what Excel was seen to
refuse, not all it would.

**Fixed before:** **sheet-copy-note** (the copy's comments part was written
empty), **table-header-control** (U+0001 stood bare in the table's part;
`_x0001_`, as sheets writes it now, opens and is kept) and
**stream-note-prefix** (a prefix left undeclared, which only the web refused).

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
| map-order-meet | two arrays whose results meet | the later one is `#SPILL!`, alone | **fixed**. Which is later: the one entered later, wherever it stands |
| **script-legacy-dynamic** | a script deletes and inserts a column beside a Ctrl+Shift+Enter array | it stays a legacy array | **fixed**, in both editors; it became a dynamic array |
| **table-header-control** | type U+0001 into a table's header | U+FFFD in its place, in the cell, the table and the formulas (in a plain cell Excel keeps U+0001) | **fixed**: U+FFFD, as Excel has it; it was a corrupt file, then a kept U+0001 |
| **spill-overwrites** | type text, or a formula, into a dynamic array's results | what was typed stays; the array shows `#SPILL!` and clears its other cells | **fixed**; the text stayed but the array still spilled around it, and the formula was lost |
| **spill-emptied** (new) | clear one cell of a dynamic array's results | nothing changes: the result stands there again | **fixed**: `set` left a gap in the results in the file, and what read them counted it as empty. It leaves the cell and says so; `clear` refuses, as before |
| **insert-turns-dynamic** | insert rows above a plain formula typed where a dynamic array stood | it stays plain | **fixed**; the full editor made it dynamic |
| **table-header-renamed** | replace a table's header by another column's name | the replaced header takes the name, the **other** column becomes `Price2` | **fixed**: the leftmost of the two keeps the name, the later one gets the number |
| **replace-loses-kind** | replace in a dynamic array whose references are `#REF!` | **a plain formula: sheets is right** | the same, and no bug |
| **full-keeps-array-metadata** | a plain formula where an array was | plain. Excel opens sheets' file, and stores the formula as plain itself: harmless | **fixed**; the full editor left the array's mark on the cell |
| **intersection-kept** | a script inserts a row above `=Data!B2:B3*2` | reads its new row: 2 | **fixed**: it kept the old row's 6 |
| **streaming-offset** | a cell changed in a large file, which `=SUMPRODUCT(SUBTOTAL(3,OFFSET(A2,ROW(A2:A9)-2,0))*B2:B9)` reads | computed | **fixed**: the streaming editor gave no result where the full one did; it reads the sheets OFFSET and INDIRECT may look at now |
| **stream-note-prefix** | insert a row below a note | the note stays | **fixed** (part 1) |
| **sheet-copy-note** | copy a sheet with a note, edit the copy | both sheets have the note | **fixed** (part 1) |
| **spill-stays-blocked** (new) | what blocks an array goes, by a clear, a row or column deleted or inserted, another array shrinking, or an unmerge (clearing the formats of merged cells unmerges them) | it spills again, over results that are empty texts too (`excel-edits/spill-again-*`) | **fixed**; it stayed `#SPILL!`, but for a clear with no empty text in the results |
| **spill-into-merge** | a dynamic array above a merged range | `#SPILL!`; the merge keeps its text | **fixed**; the merge's text was overwritten |

- **table-header-renamed:** Excel does rename the other column, so the
  fuzzer's reach rule takes that now, with that name only.
- **ref-range** (new, **fixed**): copied off the sheet's edge, a range becomes
  `#REF!` in Excel; sheets wrote `#REF!:#REF!`.
- **resize-past-cells** stays, on purpose: a table with a total row made longer
  over a value below it. Excel shifts the cells between the old total row and the
  new one up, so the value ends elsewhere than it stood; sheets refuses, and names
  the cell to move first.
- **What reads a table's cells** (new, **fixed**; `excel-edits/linked-*`): put a
  total row in or take it out, give the table another range, or copy its sheet,
  and in Excel sparklines, shapes that show a cell and names follow as formulas
  do. A resized table's total row takes what reads it along, by address too
  (`=B6`), and the cells it passes move up a row; sheets left `=B6` reading an
  empty cell. A rule or validation on another sheet follows the total row but
  does not grow with the columns. What is drawn wholly within the table's columns
  below it moves with the cells; what reaches past them stays. A total row that
  goes leaves a shape that showed it at `#REF!` and a sparkline of it empty. An
  empty last column is counted, not summed.
- **own-row-past-table** (new) stays, on purpose: a table made a range again
  while a formula on another sheet asks for its own row (`=Sales[@Units]`) from
  below the table's rows. Beside the rows, Excel writes the row's cell
  (`=T!$B3`) and works the formula out, which was `#VALUE!` before; sheets does
  the same. Past them, Excel writes the whole table as cells that go along with
  the formula (`=T!$A2:$D4`), which it never read; sheets writes the `#VALUE!`
  the formula shows.
- **Rows put in a table or taken out** (new, **fixed**;
  `excel-edits/table-rows-*`) move its own columns alone, with what reads them:
  what stands beside the table stays, a drawing too. sheets moved whole sheet
  rows, and a script's `deleteRowsAt` deleted the cells beside the table.
- **table-end-readers** (new) stays: rows go in right above a total row, and in
  Excel a name and the same sheet's dropdown over the whole column
  (`U!$B$2:$B$5`) take them in, while a rule on another sheet does not. sheets
  leaves the name and the dropdown, says so with the command that finishes it
  (`to finish: …`), and grows the rule.
- **A sheet deleted with its table** (new, **fixed**;
  `excel-edits/sheet-delete-table`): `=SUM(Sales[Units])` becomes `=SUM(#REF!)`,
  whichever part of the table it names. sheets left it, and a later table of that
  name would have been read. Names and other tables' calculated columns become
  `#REF!` too; Excel was not asked about those (AppleScript takes no name that
  reads a table).
- **A sheet's copy has names of its own** (new, **fixed**;
  `excel-edits/sheet-copy-names*`): each name that reads the sheet, the
  workbook's or the sheet's own, itself or through another name, is there again
  as the copy's own and reads the copy. A name that reads other sheets too comes
  along; one that reads only others, or no cell, does not. So `=SUM(Vals)` on the
  copy sums the copy's cells; sheets left it reading the original.
- **Unfolding shows every row of the group,** also one hidden by hand or by a
  filter that is still set (`excel-edits/group-unfold-*`,
  `linked-fold-filtered`). sheets does the same, and names the rows.
- **The count under a column of dates** gets the General format, not the dates'
  (`excel-edits/table-add-total-dated`).
- **A table column's formula goes on from its first row** (new, **fixed**;
  `excel-edits/table-insert-first-elsewhere`): with `=Data!B2*2` in its first data
  row, a row put in above that one reads `Data!B2` too, the old ones read what they
  did, and a fourth row reads `Data!B5`. sheets gave the new first row `Data!B1`,
  and in a table of one row moved the formula when a row below it was deleted.
- **Rules go with what is copied** (new, **fixed**; `excel-edits/cond-copy*`):
  whoever made it, a conditional format goes along with a copied cell
  (`copy`, `copy --format`), and so with a line copied below a list. Where the
  copy touches the cells the rule was on and says the same there (data bars, a
  fixed limit) the two are one rule; a rule that reads its own row, or a copy
  that stands apart, is a rule of its own. A cell without a rule, copied onto one,
  takes its place out of it. sheets carried only the rules `sheets cond` had
  made. `move` does the same from what is known of Excel; that was not asked.
- **range-order** stays: after such a copy the ranges of a rule are listed in
  another order than Excel lists them; they are the same cells.
- **What a line put in at an edge looks like** (`excel-edits/edge-*`): Excel gives
  a new row or column the look of the line before it, less each border the line
  after it does not share. So a row between the last line and its total, or
  below the last line, comes out without the lines its neighbours have, and a new
  week of days without the week's edge. Names do not take in a line at a list's
  end; validations and conditional formats that end on the line before do. sheets
  does the same and says what is left to do (`to finish:`): the borders, and the
  total (`=SUM(B4:B9)` over a row 10 put in below it), name, dropdown or chart
  that stops before the new line. Nothing beyond Excel's own is done unasked.
- **A copied sheet keeps the limits written in its rules,** as in Excel: April's
  copy of March checks for dates in March. Excel says so only when a person types,
  not when a program writes. sheets says it at the copy, and of each value written
  that its own validation refuses; `sheets sheet redate` moves the dates.
- **filtered-total-row** stays, on purpose: taking the total row off a table with
  a filter in use, Excel's script deletes the whole sheet row, with whatever
  stands beside the table. sheets takes out the table's cells alone.
- **What AppleScript could not show.** Every edit was made; none needed a
  person's hands. Two caveats: its `replace` goes through the old formula
  language unless told `using formula2`, which these use; and it does not
  trigger what typing does to the format of a new row.
- **What typing does below a plain range** was therefore measured by hand: a person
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

- **Rows of a table with cells beside it** (`excel-edits/beside-*`, 2026-12-23):
  - **Under a filter in use** Excel puts no cells into a table's middle ("Parameter
    error") and takes none out; asked to delete a row of the table, it offers to
    delete the whole sheet row. A row at the table's end it adds. sheets refuses where a
    hidden row is in the way, and otherwise takes the table's cells alone
    (**filtered-table-rows**, on purpose).
  - **Folded rows, and rows hidden by hand,** stay where they are. The cells pass
    through them: what was in row 6 may come into a hidden row 5. sheets refused
    these; **now it does the same**.
  - **A rule over the table and the cells beside it,** reading cells by their
    address (`=$B2>2` over A2:E10): each cell keeps its own formula, and that follows
    what it reads as a cell's would. The rule parts into one for the cells that still say
    the same and one for each lot that does not, `#REF!` where what they read is
    gone. sheets refused these; **now it does the same** (`tables_rules.go`).
  - **What stands with it** (`excel-edits/rules-parted-*`). Rules of one element
    (`<conditionalFormatting>`) part together, so a `top 2` or a duplicates rule that shares
    one with such a rule parts with it, and then counts within each part. One that has an element of its own
    stays one rule over several ranges. The first part keeps the rule's place; the others
    come after all other rules of the sheet, so where two rules colour a cell
    another may win than before. Rules that stand beside the table and read it, or in it and
    read what is beside, part as well. sheets does all of this as Excel does.
  - **rule-reads-below** stays: under a rule that reads the row below or a fixed cell in what
    was deleted (`=IFERROR($B3,99)>4`), Excel gives the cells beside the table, which did not
    move, a formula that reads other cells than it did. In sheets each cell goes on reading
    what it read, and `#REF!` where that is gone. Ranges of a validation come in another order.
  - **rule-reads-within** stays: a rule inside the table, or on a plain sheet, that reads
    another row (`=$A2<>$A1`, a line between groups) parts in Excel too when a row comes or
    goes: the cell under the new row goes on comparing with the one it had above
    (`excel-edits/rules-within`). sheets keeps it one rule, whose formula says the same
    in every row, as it did before.

### Filters

Asked of desktop Excel on 2026-12-24 by script (`excel-edits/filter-*`; the books and
questions come from `scripts/filter_books.py`). `TestFilterAsExcel` judges every filter
Excel stored there over the same cells and compares the rows hidden.

- **A list, and `=`, go by what the cell shows,** trimmed, without regard to case, a
  no-break space as a space, `ß` as `ss`, `é` not as `e`. `=10` finds no 10 shown as
  `10.00`; 10.004 shown as `10.00` is found by `=10.00`. `<>`, `>` and `<` go by
  the value and compare numbers with numbers, texts with texts.
- **filter-by-value**, on purpose: sheets takes `= 10` for the value, and ticks whatever
  its cells show (`10.00` and `10`), as a person does in the list; a date with
  its day. A value no cell shows is refused; Excel's script hides every row.
- **Wildcards** match texts alone, never a number. A value in the file that begins with
  a space matches nothing.
- **Top and average:** top 10 lets ties through; a percentage takes at least one
  row; an error in the column stops both. An average is kept in the file and
  is the one of when it was applied.
- **No edit judges the rows again.** Typing, inserting, deleting, a new row below: the
  rows stay as they are until Reapply or another condition. `to finish:` says so.
- **Applied again, or one column cleared, a filter takes in what stands right below it, a
  total too**
  (**filter-over-total**): then the total is judged as a row, and hidden. sheets
  stops at a formula summing the rows. Excel's hidden name `_FilterDatabase` stays
  behind at that, and with a new condition only that one judges the rows taken in
  (**filter-new-rows**); sheets writes both as Reapply leaves them.
- **Rows shown and hidden together:** deleting, sorting, clearing, copying and filling
  touch the rows shown alone. sheets refuses to delete or sort them so
  (**filter-hidden-among**), and otherwise says how many cells out of sight it took in.
- **A column that is filtered deleted:** the others judge the rows again; the only
  one, and every row shows. In a table too.
- **A filter shows rows hidden by hand or folded** that it lets through, and clearing it
  shows every row of its range. As soon as it shows one row of a folded group the group's
  fold mark goes, though others of its rows stay hidden (`excel-edits/filter-folded`).
- **filter-name-left**: taken off, a filter leaves its hidden name `_FilterDatabase` in the
  file. sheets takes that away too.
- **A sheet has one filter, each table its own.** Asked to filter another range inside
  the one there, Excel takes the one there; sheets refuses
  (**filter-one-range**).

### Series

Asked the same day (`excel-edits/series-*`), by script's `autofill`.

- **One number is copied, one date goes on.** Two cells give the step, three or more
  the line through them. But a number, date or name alone beside a column
  that goes on goes on too, unless another like it stands beside it.
- **Lists** (Jan, January, Mon, Monday) keep the case of the first; `Q4` is followed by
  `Q1`, `Week 9` by `Week 10`, `Item 009` by `Item 010`.
- **Months end as they began:** from 31 January by months: 28 February, 31 March. A date
  shown as `mmm-yy` goes on by months by itself. Excel's Series dialog, and `--step month`,
  keep the day: 28 February goes on as 28 March. The menu's Fill Months goes
  by month ends from a month's last day, however short the month: 28 February, 31 March;
  30 April, 31 May (`excel-edits/series-short-months`); 30 January goes on as the 30th.
  sheets keeps the day and says so: two month ends, or a 31st, give month ends.
- **growth-not-filled**: 2, 4, 8 by growth is asked for by name in Excel, and not in
  sheets.
- **fill-over-total**: filled over a table's total row Excel writes a text there; sheets
  refuses.
- **series-last-digit**: a clock's 16th digit is Excel's own rounding.

### Tables and groups

`sheets table`, `sheet copy` of a sheet with a table, and `rows|cols group` were
built on 80 edits asked of desktop Excel first (`excel-edits/cases/table-*`,
`sheet-copy-table*`, `group-*`, `hidden-rows-*`). What is easy to get wrong:

- **Making a table** unmerges the cells in its range, makes its headers texts, and
  names empty ones (`Column1`) and repeated ones (`Price2`). A range of a header
  alone gets a row put in below it. A header added beside one that counts goes on
  counting (`Q1`, `Q2`).
- **A copied table's name** is the old one with a number: how many tables the
  workbook then has, plus one (`Sales3` in a book of one), or the next free one.
- **Resizing** never moves the header. New rows get the calculated columns'
  formulas; what named a dropped column becomes `#REF!`.
- **Made a range again,** a table's formulas read its cells, its filter goes and
  the rows it hid show. Its look goes into the cells, under what each has of its
  own: the 60 styles are 18 patterns
  (`internal/xlsx/testdata/table-looks.txt`, `TestTableLooks`). sheets writes the
  colours of fills and borders as they are, not as the theme's, and leaves out
  (and says so) a style someone made, striped columns, a table with no header, and
  a dark style whose first or last column stands out.
- **A row put in** takes the group level of the row above it and shows, in a
  folded group too, which then counts as folded no longer.
- **A folded group** changes totals: SUBTOTAL 101 to 111, which every table's
  total row uses, leaves its rows out (part 3).

### Typed below a plain range

**Typing below a plain range** ("Extend data range formats and
formulas") no program can trigger, so it was typed by hand in desktop
Excel 16.118 on 2026-12-22 (`~/sheets-evals/excel/desktop-edits/`, README part c):

| Rows above with the look | A value typed takes |
|---|---|
| 2 | nothing |
| the last 3, or 4 of the last 5 | number format, font and fill; no borders |
| all 5, all 8 | the same, with the left and right borders; never top or bottom |
| 3 of the last 5, alternating | nothing |
| all, but a formula typed | the number format of the cell it reads |

The workbooks are fixtures (`testdata/edits/desktop`,
`TestTypedAsDesktopExcel`). Not measured, so given the quieter outcome:
four rows in a row (no borders). sheets departs on purpose in these, and
the report names each (`unlike Excel: ...`, in `--json` `unlike_excel`):

- a row added with `--append` is of the table: fewer than three rows do,
  and it takes all their borders, so that the table stays whole;
- `set` and `write` leave a plain range's formula column empty, which
  Excel fills down with five rows: a command writes what it was given
  (`--append` fills it, and says so);
- rows whose looks differ but not their number format (banded by hand)
  give that format: a plain 0.5 among percentages misleads;
- a formula typed takes its column's number format, not that of the cell
  it reads, and under formulas their whole look, as a row filled down has.

### Typed over a format

Excel keeps a number format someone chose (`0.00`, `dd/mm/yyyy`, a custom code)
whatever is typed, and lets go of one that typing gives (`0%`, `h:mm`, `mmm-yy`,
scientific, fractions, accounting) for another kind of value. The cases are in
`internal/xlsx/testdata/typed_formats.txt`. AppleScript sets a value as typing
does, as far as could be checked. Where it may not (a percentage, a currency or a
time over a chosen format of another kind) sheets keeps what it did, the value's
own format, until someone has typed them by hand.

### Sorting styled blanks, notes and drawings

Excel for Mac 16.118.1, 2027-01-01. Compared the saved XML of made-up
XlsxWriter files after an ascending range sort with headers:

- Sort A1:B3 by A (2, 1). The green fill and `0.000` on empty B2 move to B3;
  those on empty C2 stay there. Same with an Excel table A1:B3. Sort the
  plain range A1:C3 instead and both move.
- A visible green note on B2 moves to B3. Both ends of its VML box move
  down one row. Excel writes the same size as on a save without sorting
  (334 × 185 pt here, from 400 × 250 px), colour and visibility.
- Sort A1:C3 by B (Red, Blue). The 8 × 8 px pictures inset 20 px right and
  3 px down in C2 and C3 swap rows, offsets intact. Even `twoCellAnchor`
  with `editAs="absolute"` does this; a true `absoluteAnchor` stays put.
  In a wider sort, pictures and text boxes within a row moved for all three
  `editAs` modes. Two-cell anchors ending on the next row (even at offset
  zero) stayed put. A `oneCellAnchor` moved even at 25 px tall.
  Use one sort per workbook to check: after three other sorts on other sheets,
  one data-only sort left all drawings in place despite swapping the values.

### What names a cell follows it

Asked of desktop Excel on 2026-12-22 (`internal/xlsx/testdata/follow`: the edits
in `cases.txt`, each answer beside it), and what sheets does now in both
editors. The whole list, place by place, is [what-follows.md](what-follows.md).

| The edit | Excel | sheets |
|---|---|---|
| rows or columns put in or deleted | sparklines, scenarios' inputs, protected ranges, ignored errors, cell watches, page breaks, links of shapes and controls, anchors, a filter with its columns, a pivot table's place and source follow | the same |
| the cells a shape or control is linked to deleted | it says `#REF!` | the same |
| a sparkline's data deleted | the sparkline stays, empty | the same |
| rows above a page break deleted | the break belongs to the line after it, and goes with that | the same |
| a drawing whose rows are all deleted | goes with them, unless it does not move with cells | the same |
| the one column a filter is set on deleted, or its header row | the filter goes, and the rows it hid show | the same, and says so |
| a table takes in a row | a chart, a sparkline and a pivot table's source (a range too, not only the table's name) take it in | the same |
| the cell a link in the workbook goes to moves, or its sheet is renamed | the link keeps its address | the same, and says so |
| the cells live data (RTD) goes to move | not asked: Excel lists them again from the formulas | they follow |
| the sheet a pivot table reads deleted | its source keeps the name | the same |
| rows through a pivot table or a what-if data table | refused | refused |
| the input cell of a data table deleted | the table is marked so (`del1`), its address kept | the same |
| two rows above a what-if data table | the table loses its first row | **differs, on purpose:** the table moves whole |
| the table column a slicer is on deleted | the slicer goes | **refused** |
| a name renamed to one a LET or LAMBDA uses for its own | allowed | **refused:** the formula would mean something else |
| a calculated column of a running balance (`=N(C3)+B4`), a row put in | the column's formula stays as most rows have it | the same |
| the column a table was sorted by deleted | that sort condition goes, others stay | the same |
| a consolidation's source | the range stays as it was entered; the sheet's name follows | the same |

The test that holds sheets to these answers passes over three lines:

- **The end of a pivot table's place.** Excel refreshed the pivot table as it
  opened the recorded file, and filled `B4:C12` or `B4:C7` by its data; sheets
  refreshes nothing. Where it begins is compared.
- **The what-if data table** two rows went in above, as in the table.
- **Ignored errors where a table was made** (`table-grows`): Excel dropped them
  making it. sheets did not make that table; growing it is what is compared.

Cuts were not asked (AppleScript cuts through the clipboard): what sheets leaves
behind when cells are cut from under a drawing or a sparkline, it says.

## 3. Formulas

The first asking (2,708 formulas) found 293 differences of 42 causes. The engine
run of 2026-12-22 took them one by one and asked 5,587 more formulas: the engine
as it was got 2,131 of the 8,295 wrong. An audit then found more of what an edit
stores, and 1,191 formulas were asked for it: whole columns, unions, hidden rows,
wildcards, and a sixth blind batch. Every new case is in the lists, but
only those asked **blind**, before the engine was changed for them, measure
anything:

| Asked blind | Wrong at first asking |
|---|---|
| 191 ordinary formulas | 0 (8 unknown) |
| 169 hard ones, with only the core rules in | 24 |
| 2,416 made at random, functions, ranges and arrays within each other (`cases/blind.txt`), in six batches of 300 to 450 | 5, 5, 6, 2, 2 and 2 |

**The random ones are the hard test,** and odder than what people write. The
engine that had none of the 191 wrong had 241 of them wrong, nearly all plain
formulas (next heading), so what looked finished was not. Each batch's mistakes
were fixed before the next was made. The last three had 6 wrong of 1,267: expect
about 1 in 200 of such formulas to be wrong still. **A fresh batch after every change to the engine** is the habit to keep;
its score belongs here. The others were asked while the rules were being
worked out: they show what is held.

In the formulas, `~=` is a dynamic array and `=` a plain formula.

### The newer functions

LAMBDA and what goes with it, GROUPBY, PIVOTBY, PERCENTOF, the REGEX functions,
TRIMRANGE and the trimmed references, TREND, LINEST, GROWTH and LOGEST: asked on
2026-12-23, before they were built, of desktop Excel and the web. The cases
(`cases/lambda.txt`, `groupby.txt`, `pivotby.txt`, `regex.txt`, `trimrange.txt`, `trend.txt`)
hold each function this many times:

| | | | |
|---|---|---|---|
| LAMBDA 450 | MAP 100 | REDUCE 54 | SCAN 23 |
| BYROW 66 | BYCOL 13 | MAKEARRAY 28 | ISOMITTED 12 |
| GROUPBY 490 | PIVOTBY 170 | PERCENTOF 60 | TRIMRANGE 70 |
| REGEXTEST 251 | REGEXEXTRACT 147 | REGEXREPLACE 126 | LINEST 60 |
| TREND 68 | GROWTH 19 | LOGEST 17 | trimmed references 79 |

No answer sheets gives differs from desktop Excel's. All were typed too
(`excel-typed.txt`), and the 1,678 typed ones whose work ends soon, stored by both editors in 17
workbooks, open in desktop Excel and in Excel for the web without a repair and with the same values
(`TestTypedBooks`). A made-up range plan of 3,000 rows, summed by brand and season,
agrees cell by cell (`internal/cli/plan_test.go`; the 18 formulas take 0.4 s).

**Asked blind,** of the web: 1,500 formulas made at random from these functions within each
other, over the lists' data. The first 900 had 2 wrong (the two rules that follow), and the
600 made after those were fixed had none; 56 of the 1,500 are unknown.

**Asked to be built later:** look-ahead and look-behind, references back to a group,
atomic groups, possessive repeats, `\K` and the patterns of XLOOKUP and XMATCH (some 100
cases in `regex.txt`), and ARRAYTOTEXT and EXPAND (`expand.txt`). sheets says all of them
are unknown; Excel's answers are there for whoever builds them.

**What is easy to get wrong:**

- **A function that gives an array for a group** (`LAMBDA(x,INDEX(x,1))`, `x+1`): the
  cell shows `#VALUE!`, but the result holds the array. INDEX finds it again;
  SUM and COUNTA over the result take each of its values on the desktop, and on
  the web are `#N/A` and count one. Unknown where another function reads it.
- **A blank cell a LAMBDA gives, from beyond what its sheet uses:** SUM and MAX
  over the result are `#N/A`; one between filled cells counts as any blank. Unknown
  too, for where the used range ends hangs on looks and on what was there once.
- **How deep a LAMBDA goes.** Excel has room for 16,384: a call takes its
  parameters and two more, a name of LET one. Past it the formula is `#NUM!`,
  which IFERROR does not catch. The 21st MAP within a MAP is `#VALUE!`. sheets
  stops a formula that works too long (4 million steps, some 2.4 s) as unknown.
- **A name of LET that is also a function's** (`=LET(f,5,f(1))`): called, the
  function comes first, so a LAMBDA named `sum` is not what `sum(1)` calls.
- **A LAMBDA never called** is `#CALC!`, and its TYPE is 128.
- **Headers are guessed** where GROUPBY is not told: the first value is a text and
  no other is. A column with texts and numbers below is `#VALUE!`.
- **Sorted by a column of values** with the totals left out, GROUPBY gives a
  subtotal of every field. The sort goes by the function's own result, before it is
  put in a table's form; blanks come first when a table goes downwards.
- **A group of one row** is still an array: ABS or LEN by name is `#VALUE!`.
- **Patterns are PCRE2's,** with a set's operators on: `[[]` is refused, `[a&&b]` is
  an intersection. A dot does not take a carriage return. A pattern that tries
  too much is `#VALUE!`.
  - No match is looked for between a carriage return and its line feed, unless the
    pattern names one of them: `\sM` finds nothing in `Size:`, CR, LF, `M`, and `\nM` does.
  - `[.,.]`, `[=,=]` and `[..]` are refused, for what PCRE2 calls collating elements;
    `[.,x]` is a set.
  - `\0` in a replacement is refused; `$0` is the whole match.
  - `\P{Lu}+\D` finds nothing in `..--..`: PCRE2 takes the two for having no
    character in common. Unknown here.
  - A group's name takes any letter: `(?<é>b)` and `$é`.
- **A name of LET or LAMBDA spelled like a cell** is taken (`k2`, `q1`, `tax2024`,
  `r1c1`). Refused when typed: a row or a column as R1C1 has it (`r2`, `c5`, `rc2`), a
  name with a point, TRUE and FALSE. A file may hold those, and Excel opens it;
  one that starts with a digit it does not (`refusals.go`).
- **Columns that say the same** in LINEST: the longer one stays, the other
  gets 0.
- **A trimmed reference through INDIRECT or CELL** is `#NUM!` on the desktop, and
  `#REF!` or an address on the web: unknown here.
- **An array's result through INDIRECT**: `INDIRECT("C1#")` is the cells the array in C1 fills,
  and `#REF!` where C1 holds none.

**linest-digits:** over the plan's 3,000 rows Excel's LINEST gives the intercept
`0.44351548110165595`, the web `0.443515481101628`, and exact sums
`0.4435154810942…`, which sheets gives. Excel rounds as it goes: from the 11th digit
on its LINEST and TREND over long columns are its own. Over the cases' short ones
the two agree.

**Unknown on purpose** (some 190 of the 1,994, over half of them asked to be built later), each with its reason: look-ahead,
look-behind, references back to a group, atomic groups, possessive repeats and other
patterns Go or this matcher might read otherwise; ARRAYTOTEXT, SKEW, KURT, AREAS and
EXPAND, which sheets lacks, as a function by name; a filter with blanks, options given as
arrays, and one function with a name beside it for several columns, in GROUPBY; the
statistics of a LINEST with a constant column or an exact fit of numbers that are not
whole, and a REDUCE whose LAMBDA gives an array of one.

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

### Typed formulas, plain or dynamic

Excel 365 stores what is typed as a **dynamic array** where several values can
reach the result, or stand where one value is wanted, and plain where not. It
goes by the text alone: `=SUMPRODUCT((A1:A8>5)*B1:B8)` is stored as a dynamic
array though it gives one number, and `=SUM(A1:A8)` plain. Every listed formula
was typed into desktop Excel (`scripts/oracle.sh record-typed`), and sheets
stores all but these the same way (`internal/engine/stored.go`,
`TestTypedAsExcel`, both editors):

- **IFS and SWITCH of single values** Excel always stores as a dynamic array.
  sheets stores them plain: same result, and a cell that older programs read.
- **`A1:A1`**, one cell written as a range, likewise.
- Six formulas sheets stores as a dynamic array and Excel plain. The result is
  the same.

`internal/xlsx/testdata/excel-typed-known.txt` lists them, each with why.

### Numbers as text

In the `numbers-as-text` edit, COUNTIF over 12, "12", "012", 13 and "other"
gives 3 for `"=12"` and 4 for `"<>12"`: **both** count "12" and "012".
In the same workbook `AND("x",TRUE)` gives TRUE and `TEXT(-0.001,"0.00")` gives
"0.00".

### Hidden rows

- **SUBTOTAL 101 to 111, and AGGREGATE with option 1, 3, 5 or 7,** leave out
  hidden rows, also those of height 0. Hidden columns do not matter.
- **SUBTOTAL 1 to 11 leave out every hidden row of the sheet while a filter is
  in use there,** the sheet's own or a table's: also rows hidden by hand, and rows
  outside the filter. Under filter buttons with nothing chosen they count all.
  In `subtotal-manual-hide`, for 1 to 5 with 3 hidden by hand, functions 9 and
  109 give 15 and 12 with buttons alone, 6 and 6 when filtered to odd numbers.
- **AGGREGATE with an even option** counts them always.
- **Subtotals within the range** are passed over: a cell whose formula calls
  SUBTOTAL or AGGREGATE anywhere, by functions 1 to 19, with options 0 to 3.
- Deleting a filter's header row takes the filter away and shows what it hid.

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
| **finance-iteration** | 15 | IRR, XIRR and RATE stop iterating at another point: they differ from the 8th to the 13th digit, or by less than 1E-9 around 0 | `=IRR(D!I1:I8)` | `0.14060710295927348` | `0.14060710296616877` |
| **mac-characters** | 5 | CHAR and CODE above 127 use the Mac's own character set on a Mac. sheets answers as Excel for the web does, which runs on Windows | `=CHAR(128)` | `"Ä"` | `"€"` |

## 4. What sheets says is unknown

393 of the 9,486 cases, and 390 formulas of the corpus (it was 1,097).

| Corpus formulas | Why | Why it stays |
|---|---|---|
| 195 | TEXT with month or day names, and what reads them (5 workbooks) | in the language Excel is set to, which the file does not say |
| 140 | text read as a number or a date, or compared with one (`"1,200"`, `"5/3/2020"`) | likewise |
| 42 | one workbook (48588) whose formulas read their own column through INDEX | sheets sees a circle, and Excel calculates it: it follows only the cells it comes to read. Its exact rule was not asked, so sheets does not guess it |
| 11 | FILTERXML (8), and a formula sheets cannot read (3) | not built |
| 2 | cells of another workbook the file keeps no values of | not blank as far as sheets can tell |

**A number among text codes** (`4.2` typed under `"4.1"`, `"4.3"`) makes a SUMIFS
that looks for the code `"4.2"` unknown, and that stays: where the decimal sign is
a point Excel counts the number in, where it is a comma it does not, and the file
does not say which. The mistake is the number. sheets names it (`to finish:`)
with the command that keeps it as text, and then the result is known.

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

**Unknown on purpose where sheets once answered, and rightly** (22 of the cases).
Each kind got others wrong:

- **Whole columns in a few shapes** (8): `=SUM(TAKE(A:A*2,3))`, and DROP,
  CHOOSECOLS, HSTACK, TRANSPOSE, XOR and ROW over `A:A` worked out. An array of
  a whole column goes on past the last filled row: `=SUM(--(A:A=""))` counts the
  empty rows too, and sheets left them out. It follows them now, or says unknown.
- **OFFSET by an array of one value** (9): `=OFFSET(D!A1,TAKE({1;2},1),0,2,1)`.
  Excel gives a reference inside an array there, which some functions take and
  others do not.
- **RATE over twenty tries** (3): `=RATE(360,-1000,100000)`. Whether Excel finds
  one depends on its iteration.
- **`TEXT(0,"0_;;;mmm")`** (2): `_` and `*` take the next character with them, so
  the format has a month in it, in Excel's language.

### What an edit stores

The engine being right is not enough: a result must also be worked out again when
something it reads changes. What a formula reads and does not name as such is
followed now, in both editors (`internal/xlsx/beyond.go`, `kept_links_test.go`):

- **A range that stretches:** `=SUMIF(A1:A9,1,B1)` adds up B1:B9, and LOOKUP goes
  on past a result range that is too short.
- **Sheets at once:** `=SUM('Jan 1:Mar 2'!A1)`. A quoted one was taken for a
  sheet of that name, so its result stayed when a cell it reads changed. sheets
  does not compute them: the result goes when one does, and stays when none does.
- **Cells an array formula fills** stand for that formula: `=SUM(E1:E2)` over
  the results of an array kept its old sum.
- **A result kept though out of date** (another workbook's table) is unknown to
  all that read it, by INDIRECT and OFFSET too, and stays in the file whatever
  else sheets cannot compute in it.
- **A range whose end is worked out:** `=SUM(A1:INDEX(C:C,3))` hangs on every
  cell the end may refer to.
- **Rows shown or hidden, and sheets moved:** SUBTOTAL and AGGREGATE follow a
  filter, an advanced one too, a row given a height, and names of names; a sum
  over `Jan:Mar` follows a sheet moved into or out of it.
- **The stamp** by which sheets knows its own results covers tables and the values
  kept of other workbooks. An early one does not vouch for SUBTOTAL or AGGREGATE
  in a workbook with hidden rows, which those builds got wrong.

### The @ Excel shows

A program that writes files for older Excel stores `=VLOOKUP(A:A,D:E,2,0)` as a
plain formula, which takes one cell of A:A. Excel shows `=VLOOKUP(@A:A,D:E,2,0)`,
and stores that text, typed, as it was. sheets shows and stores the same: 40 plain
formulas as desktop Excel shows them, and 31 typed with an `@`
(`excel-edits/shown-with-at`, `typed-with-at`). One that takes its range whole
though it is plain has no `@`: `=SUMPRODUCT(ABS(A2:A9))`, `=LOOKUP(2,1/(A2:A9>2),B2:B9)`.
Of 60,066 plain formulas in 890 workbooks, 1,490 are shown with one, and each,
typed as shown, is stored as it was, or as a dynamic array that gives the same
(`TestShownTypesBack`). What is left: a plain formula over an array written out
(`=SUM(1*VLOOKUP({2;1},A1:B9,2,FALSE))`) looks up the first value alone, there is no
`@` to say so, and typed again it looks up both, in Excel too. `replace`, and a
script that writes a cell's formula back to it, keep it plain (`both/meant.txtar`).

In an Excel table no array spills: `=B2:B3*2` typed there is `#SPILL!`
(`excel-edits/array-in-table`).

## 5. Excel for the web is not desktop Excel

67 of the first 8,295 cases, and one workbook. Desktop's answer is the one the tests
use; the web's is beside it in the recorded files.

- **Text order** is the system's, so sheets works out both and answers where they
  agree. On Windows a hyphen or an apostrophe is passed over unless nothing else
  differs (`="co-op"<"coop"`: desktop TRUE, web FALSE). Symbols and some accents
  stand in another order (å before ä on the Mac). The Mac takes characters for
  those they stand for: ² for 2, № for No, ア for あ. A formula that meets such a
  pair is worked out in both orders, and is unknown only where the results differ.
- **Only an English Excel was asked.** Here `="Öl"<"Zebra"` is TRUE.
  Swedish puts å, ä and ö after z. A result depending on that choice is unknown.
  A sort is given the language (`sheets sort --language sv`); its order is that of macOS,
  which Excel on the Mac is taken to go by. Excel itself was not asked.
- **DATE with a year from 10000 on**, and months that bring it back: #NUM! on
  desktop, a date on the web.
- **CHAR and CODE above 127:** the Mac's own character set against Windows'
  (`=CHAR(128)`: `Ä` on this Mac, `€` on the web).
- **SIN, COS and TAN near π** (`=SIN(PI())`: 1.2246E-16 against 1.2251E-16).
- **`COLUMN(IF(…))`** in corpus workbook 1_42354: sheets and desktop agree.

- **Of the newer functions,** 9 of 1,994: `=LET(f,5,f(1))` is `#VALUE!` on the
  desktop and `#NAME?` on the web; `=IF({TRUE;FALSE},LAMBDA(x,x+1),LAMBDA(x,x+2))` is
  `#CALC!` and `#VALUE!`; the two trimmed references above; and GROUPBY over texts
  with a hyphen or an apostrophe, in the system's order; and three that read an array
  within GROUPBY's result.
  `=LAMBDA(x,ROW(x))(D!A3)` stops Excel for the web (it answers 503), and is 3 on
  the desktop.

These follow the machine, so another desktop may differ again. A Windows Excel
is worth asking once: what holds for Windows here is what the web says.

## 6. Smaller things

- **csv-wrap:** a cell with a line break, from a CSV through `fmt`, does not
  wrap (pack file 18): Excel shows one line.
- **The corpus's own files:** 1,377 formulas in 11 workbooks hold a result
  Excel does not give (1,031 of them a missing space at a text's end). A stored
  result is no proof of what Excel says.
- **long-numbers** (**fixed** 2026-12-23): a result such as 1E+300, in a spill or
  copied, was written out in 301 digits, and Excel called the file corrupt. It is
  stored with an exponent now, as Excel does.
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

Recorded, and needing no Excel again: the 9,486 answers, the 9,415 typed
formulas, the edits, the
corpus's 400 workbooks and the 270 of eval C (`~/sheets-evals/excel/`).

**Still needs Excel**, for as long as sheets changes:

- **Does a file sheets saves open?** No recording answers that for tomorrow's
  files. Run the pack through Excel before a release.
- **A new function, or a new case,** has no answer until it is asked.
- **What an edit does** that is not among those recorded.
- **What was never asked:** Excel on Windows; another language or region (this
  Mac's shows `.` and `$`; TEXT, VALUE, DOLLAR and DATEVALUE depend on it).
- **What needs a click:** the pack's dialogs, hovers and refusals, listed in
  [excel-pack.md](../evals/results/excel-pack.md).

Desktop Excel answers the first three without Graph, but only while it is
licensed. One month's subscription refreshes everything:
[excel-oracle.md](excel-oracle.md).
