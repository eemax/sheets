# sheets

A command-line tool for spreadsheets, built for AI agents. Its core is
changing a workbook people already use, the way Excel would, and then
saying what the change did and what it cannot vouch for. Python can write
the file; `sheets check` is the on-ramp that computes, fixes and checks it.

It also reads Excel files without flooding an agent's context window and
writes data with sensible types. Further down, the house style: an
opinionated look applied in one command.

```
$ sheets info q3.xlsx
q3.xlsx · xlsx · 1.1 MB · 1 sheet
Orders  A1:I20001 · 20000 formulas
  A1:I20001  table · 20000 rows · Order ID, Date, Region, Customer, Product, Units, Price, Discount, … (+1)
next: sheets peek q3.xlsx Orders

$ sheets peek q3.xlsx Orders --sample 0
Orders!A1:I20001 · table · header row 1 · 20000 rows
col  header    type        filled  values
A    Order ID  integer     20000   100000 … 119999
B    Date      date        20000   2026-01-01 … 2026-09-27
C    Region    text        20000   West, South, East, North
D    Customer  text        20000   "Customer 583", "Customer 484", "Customer 30", … 800 distinct
E    Product   text        20000   Doohickey, Gadget, Widget, Gizmo
F    Units     integer     20000   1 … 500 · sum 5014027
G    Price     currency $  20000   12.5, 7.25, 120, 30
H    Discount  percent     20000   5%, 0%, 10%, 15%
I    Revenue   decimal     20000   =F{r}*G{r}*(1-H{r}) · 6.1625 … 60000 · sum 195082686.525
next: sheets read q3.xlsx 'Orders!A1:I20'
```

## How well it works

**SpreadsheetBench Verified.** On 90 tasks from it, with Sonnet:

- **Pass rates:** sheets 81, the Excel MCP server 80, Python with
  Anthropic's xlsx skill 72, and plain Python (openpyxl, pandas) 71.
- **Cost:** sheets used about half the MCP server's cost and 40% of its
  turns.
- **Where Python lost:** openpyxl stores newer functions such as
  AGGREGATE without the prefix Excel needs, so Excel shows `#NAME?`.
  That cost the two Python setups 7 and 9 tasks; `sheets lint` now flags
  it in files a script wrote.

**Our own 18 tasks.** On Sonnet, Haiku and Opus, every tool passes
nearly all of them. sheets is the only one that leaves its files with
formula results stored (45 of 45, against 0–4), so pandas and previews
read values instead of blanks.

**Carrying a living workbook on: not better than Python.** On three tasks
written to be hard and held back until the end (add rows, columns and a new
month to a workbook in use; 10 runs of each), sheets made 104 mistakes in
1,140 checks, against 56 for plain Python and 54 for Anthropic's skill, at the
same cost. Most were in the finishing: a new row's borders, a copied sheet's
date limits, a dropdown short of what was added. An edit now ends by naming
what it left unfinished, with the command for it; that has not been compared
with Python on new tasks yet
([the test](evals/results/heldout-claims.md),
[what changed](evals/results/living-workbooks.md)).

See [evals/results](evals/results).

## Install

```bash
go install github.com/eemax/sheets/cmd/sheets@latest
sheets skill --install    # teach Claude Code to use it (~/.claude/skills/sheets)
sheets update             # later: the latest release, and the skill with it
```

**The daily look for a new version.** At most once a day, beside a command, sheets
reads one small file of its latest release from github.com, in the background: no
command waits for it. It sends no account, no identifier and nothing about you,
the machine or a workbook; GitHub sees the network address, as with any request.
If there is a newer version, one line on stderr says so, at most once a day.
`SHEETS_UPDATE=off` or, for good, `sheets update --off` ends both, and CI never
has them. `sheets update --check` looks at once and changes nothing. What is
kept, how an update is made and what its checksum proves:
[docs/updates.md](docs/updates.md).

### The agent skill

[skills/sheets](skills/sheets) is an [Agent Skill](https://agentskills.io):
a `SKILL.md` that tells agents when to reach for `sheets` and how to use it
(the commands used most, a check before finishing, and the gotchas), and
`references/`, one file per topic of the guide, which the agent reads when
a task needs it. Only the skill's name and description stay in an agent's
context; the instructions (about 1,600 tokens) load when a task involves a
spreadsheet, and a reference (60 to 800 tokens) only when its topic comes
up.

| | |
|---|---|
| `sheets skill --install` | `~/.claude/skills/sheets`, for Claude Code |
| `sheets skill --install --agents` | `~/.agents/skills/sheets`, for VS Code, Codex and other agents |
| `sheets skill --install --project` | the current project's `.claude/skills` (with `--agents`, `.agents/skills`) |
| `sheets skill --install --dir DIR` | `DIR/sheets` |

The skill comes from the binary, so installing it again after updating
`sheets` keeps the two in step (`sheets update` does, unless you edited it).
Its frontmatter uses only the fields of the
specification, so it also loads where other fields are refused (claude.ai
uploads). A test checks it against the specification and keeps
`skills/sheets` the same as what `sheets skill` writes; after changing the
guide, run `go run ./cmd/sheets skill --install --dir skills`. To check it
with the specification's own validator:

```bash
uvx --from "git+https://github.com/agentskills/agentskills#subdirectory=skills-ref" skills-ref validate skills/sheets
```

Agents without the skill can run `sheets agent-docs` for the same
instructions, and `sheets agent-docs TOPIC` for a topic.

## Commands

| Command | What it does |
|---|---|
| `info <file>` | Lists sheets, used ranges, detected tables and titles, named ranges |
| `peek <file> [sheet\|range]` | Profiles each column: type, value range or distinct values, formula patterns, sample rows |
| `read <file> [range]` | Prints cells with row numbers and column letters, paged; `--formulas`, `--format tsv\|csv` gives all of the range |
| `find <file> <text>` | Finds cells by value; `--regex`, `--exact`, `--formulas` |
| `query <file> [sql]` | SQL (SQLite) over the detected tables, which it only reads; `--schema`, `--format csv\|tsv\|json` gives every row, `--into Sheet` writes the result back, `--with other.xlsx` reads others beside it |
| `lint <file>` | Finds error values, broken references, inconsistent formulas, totals that miss rows, numbers stored as text, ...; exits 1 on errors |
| `diff <old> <new>`, `diff <file>` | Compares workbooks with rows and columns aligned first; with one file, shows what the last change did |
| `chart add\|set\|list\|delete` | Adds charts in the house style, refusing ones that would mislead |
| `render <file> [sheet\|range]` | Draws a sheet to PNG (or HTML) with its formatting and charts, for agents that can look |
| `write <file> [sheet!cell]` | Writes TSV/CSV/JSON from stdin with type inference; `--append` (into the table named, or the one whose headers match, above its total row), `--clear` |
| `set <file> <cell> <value>...` | Sets cells or formulas; a range or a table column (`Sales[Margin]`) fills down with shifted references |
| `table add\|resize\|rename\|total\|style\|remove` | Makes Excel tables (Insert › Table) of ranges, changes them, and turns them back into ranges, as Excel does |
| `rows group\|ungroup\|fold\|unfold`, `cols …` | Groups rows and columns (Data › Group), and folds them away |
| `rows insert\|delete`, `cols insert\|delete` | Insert or delete rows and columns; references follow, and broken ones become `#REF!` and are reported |
| `sheet add\|rename\|delete\|copy\|move\|hide\|show` | Manage sheets; renaming updates every reference, deleting refuses while it is referenced |
| `fmt <file>` | Strips formatting and applies the house style, keeping what style, cond and view set; `--preset finance`, `--as COL=type`, `--check`, `--reset` |
| `style <file> <target> <prop>...` | Fills, fonts, number formats, borders, alignment, widths, merges on cells; `--show` prints how cells look, `--list` the record fmt keeps |
| `cond <file> <target> <condition>` | Conditional formats: comparisons, top/bottom, averages, duplicates, text, formulas, colour scales, data bars, icons; `--list`, `--clear` |
| `validate <file> <target> <rule>` | Data validation: dropdown lists, number, date and length limits, formulas; `--prompt`, `--error`, `--warn`, `--list`, `--clear` |
| `view <file> [sheet]` | Freeze panes, tab colour, gridlines, zoom, hidden rows and columns, filter buttons, active sheet |
| `sort <file> <target> <col>[:desc]...` | Sorts a table's rows as Excel does, `--language sv\|da\|nb` by that alphabet; refuses a sort that would change what a formula means |
| `filter <file> [target] ['Column condition'...]` | Hides the rows that do not meet the conditions, as Excel's filter buttons; without any says what is filtered; `--clear`, `--off`, `--replace`, `--reapply` |
| `fill <file> <range> [start [next]]` | Goes on with a series as Excel's fill handle does: months, weekdays, dates, numbers; `--step`, `--count`, `--until`, `--right` |
| `copy <file> <from> <to>`, `move` | Copy (formulas shift; `--values`, `--format`) or cut and paste (references follow) |
| `clear <file> <target>` | Clears contents; `--format`, `--notes`, `--links`, `--all` |
| `replace <file> <find> <with> [target]` | Find and replace in values, or `--formulas`; `--exact`, `--regex` |
| `note`, `link` | Notes and hyperlinks on cells; `--list` |
| `convert <from> <to>` | Between .xlsx and .csv/.tsv; `--like original.csv` writes the way that file is written |
| `do <file>` | Runs a script of commands against one file: one save, one undo step, nothing saved on an error |
| `script <file> [script.ts]` | Runs an Office Script (TypeScript or JavaScript, Excel's ExcelScript API) against the file: reads give computed values, one save, one undo step |
| `undo <file>` | Restores the file to before the last change sheets made; `--list` |
| `functions [word]` | Lists the functions sheets calculates, with their arguments |
| `agent-docs` | Prints the guide for agents: the skill's instructions, a topic (`agent-docs style`), or `all` ([agent-docs.md](internal/cli/agent-docs.md)) |
| `skill` | Prints the agent skill's `SKILL.md`, or installs the skill folder (`--install`; see [The agent skill](#the-agent-skill)) |

Every command takes `--json`, and every command that changes a file takes
`--dry-run`. Every command that changes a file ends with a short change
report, in under 15 lines (`change` in `--json`): cells written, values
moved downstream, new errors and unknown values, features lost (charts,
validations, sparklines, links, pivot tables and more), and how the lint
findings changed. A batch (`do`, `script`) reports once, for all of it.
`check --against` gives the whole report.

`style`, `cond` and `validate` take a range, a sheet, or a table reference
in Excel's syntax, named by a sheet holding one table or by an Excel table:
`Sales[Revenue]`, `Sales[[Units]:[Revenue]]`, `Sales[#Headers]`,
`Sales[#Totals]`, `Sales[[#Totals],[Units]]`. `set` takes a table
reference too, to fill exactly a column's data rows:
`sheets set book.xlsx 'Sales[Margin]' '=E{r}/D{r}'`.

```bash
sheets do report.xlsx <<'EOF'
write Sales!A1 -i sales.csv
fmt
style 'Sales[#Headers]' fill=lightblue
style 'Sales[Revenue]' format=currency decimals=0
cond 'Sales[Margin]' '< 0' color=red bold
validate 'Sales[Region]' list North,South,East,West
view Sales --freeze B2
EOF
```

### Formulas

- **Modern functions:** newer Excel functions (XLOOKUP, IFS, TEXTJOIN,
  LET, LAMBDA, ...) are stored with the prefixes Excel's file format needs;
  without them Excel shows `#NAME?`.
- **Dynamic arrays:** functions that return arrays (FILTER, UNIQUE, SORT,
  SEQUENCE, ...) are stored as dynamic arrays and spill, their whole
  result saved in the cells they fill, as Excel saves it (`#SPILL!` when
  values are in the way). So are formulas
  computing over a range where one value goes (`=SUM(IF(A2:A9>5,B2:B9))`),
  as Excel 365 stores them, so Excel computes them over the whole range
  rather than one cell of it.
- **Feedback:** after a write, `sheets` reports what each formula evaluates
  to:
  - a few sample values
  - every error, with the cell
  - formulas its calculator cannot evaluate, which Excel computes on open
- **Table syntax:** `Sales[Revenue]` in a formula, naming a sheet's table
  rather than an Excel table, is written as the range it stands for, which
  Excel can read. Appending rows fills the table's formula columns and
  grows formulas covering a table column whole, as an Excel table does.
- **Row placeholder:** `{r}` stands for "this row" in written formulas, the
  same notation `peek` uses for formula patterns. So
  `write --append` with `=C{r}*D{r}` lands right whatever row it ends up on.

### Query, lint, diff

- **`query`** turns every detected table into a SQLite table named after
  its sheet (or Excel table name), with header labels as columns. Numbers
  stay numbers, dates become ISO text, total rows are left out and named, and `_row`,
  where a query names it, points back at the sheet row. A report in sections under one header is
  one table, with a `_section` column naming each line's section. `--into`
  writes the result as a new table keeping the source columns' number
  formats. Cells whose value is an error or unknown are named, and a result that
  hangs on one is written only with `--leave-out-unknown`.
- **`lint`** checks for error values, `#REF!`, unknown functions, cells
  that break their column's formula pattern, rows a formula column misses,
  total rows whose ranges miss rows, sums that count a total twice, lines
  reading another line than their label names, numbers stored as text,
  references to Excel tables that don't exist, array formulas stored for
  older Excel, duplicate headers, merged cells in tables, hard-coded
  constants repeated in formulas, external links and volatile functions.
  `--fail-on` sets the severity that exits 1.
- **`diff`** aligns rows (patience diff over row contents, then keys) and columns
  (by heading and contents) before comparing cells, and detects renamed sheets, so an
  inserted row is one change, and an edit under a sort is named. `sheets diff book.xlsx` compares with the undo history.

### Charts and render

- **Charts** come in column, bar, line, area, pie and scatter, plain or
  stacked, with defaults chosen from the data. In the house style the title
  makes the point, what it speaks of has the one colour, the rest is grey,
  and names and figures stand on the marks; a plan stands behind its outcome,
  and money and its percentage get a band each. They are Excel's own charts,
  in the workbook's font and colour, and are drawn again after each edit.
  More than 8 series, pies over 6 slices and mixed units on one axis are
  refused ([docs/charts.md](docs/charts.md)).
- **`render`** draws the sheet the way Excel shows it: number formats,
  fonts, fills, borders, merged and wrapped cells, banding, hidden rows,
  charts. It frames it with column letters and row numbers, so an agent
  can check its work visually.

### Undo

Every change keeps the previous version of the file in the user cache
directory (`SHEETS_CACHE_DIR` overrides it; `SHEETS_UNDO=off` disables it).
`sheets undo` restores the last one. It refuses if the file was changed by
something else since.

What is kept has bounds:

- 20 versions per file, none older than 30 days;
- nothing of a file that has been gone for 7 days, counted from when sheets
  first sees that it is gone, and anew where it last looked more than 3 days
  ago;
- 1 GB in all: past it the oldest versions go first, of whichever file.

The latest version of a file that is still there and was changed in the last
day stays, whatever its size. So does, for 90 days, that of a file sheets
cannot tell of: its disk is not connected or does not answer, or its folder
is there and empty, as one is where a disk goes. sheets looks over what it keeps at most once a
day, a small part at a time while it saves other changes, so for a while
there may be more than that. After a month without a change to look over, or
a clock that jumped as far, the first look lets go of nothing.
`sheets undo --list` shows what a file has.

### Large files

A CSV file is edited as it is: one cell of 200,000 rows takes about a second
and 250 MB. `render` opens only the rows it draws, and those their formulas
read.

A workbook over 1 MB is kept parsed in the user cache after its first
read, keyed by a hash of its contents and the `sheets` build. Later
commands on the same file skip the parse: `info` on a 14 MB,
200,000-row file goes from about 1.3 s to 0.2 s. `SHEETS_CACHE=off` disables
the cache. It holds at most 32 files and 2 GB, dropping the least
recently used.

Edits stream. Writing values, inserting and deleting rows, appending to a
table, sorting plain rows and filtering rewrite only the sheets that change, row by row, and copy every
other part of the file as it is. On the 200,000-row file a one-cell edit
takes 1.2 s with the parse cached, 3 s on a first read (10 s through
excelize), and deleting 1,000 rows 3.1 s (4.6 s); on a 20,000-row file
deleting 1,000 rows takes 0.8 s instead of 19 s. The first edit that
streaming does not cover (styling, columns, sheets, copy/move, notes;
also listing styling) hands the session to the full editor: what was done
so far is rendered in memory and the editor opens that.
`SHEETS_STREAM=never` turns streaming off, or gives a file size in bytes
from which to stream. A randomized test makes the same edits both ways on
a set of workbooks and checks that a reader sees the same files.

## In a program

A Go program can keep a workbook open and do to it everything the command line
does to a file, with the same words and the same answers. The package is
`github.com/eemax/sheets`:

```go
book, err := sheets.Open("Costs.xlsx", data)
change, err := book.Run(sheets.Cmd("set", "Costs!B4", "12.50"))
for _, c := range change.Cells() {
    fmt.Println(c.Place, c.Before, "→", c.After) // each cell that moved with it
}
book = change.After // the one before is still what it was: going back is keeping it
```

A `History` holds the workbook and its changes, and takes any of them out
again, whatever came after it:

```go
history := sheets.NewHistory(book)
history, err = history.Then(change)    // and so on, for each
history, err = history.Without(2)      // as if the third had never been made
```

The changes after it are made again for the same cells, wherever they stand now,
each formula of a filled column led by itself. Where that cannot be told it is
refused, with every change that stands on it, each with its reason, and the
history without them beside it. A history can be kept as JSON over a restart; if
an update of sheets makes one of its changes come out otherwise, those before it
are kept.

A large workbook need not be waited for, and what a filter or a sort would do can be
asked without doing it, in the words of the commands:

```go
book, err := sheets.Begin("Products.xlsx", data) // its first rows are there at once
units := sheets.Condition{Words: "Units > 100"}
shown, err := book.Filter("Products", units)                      // which rows
states, err := book.Choices("Products", "State", units)           // what the button offers, and how often
rows, err := shown.Order("Price:desc")                               // in which order
change, err := book.Run(sheets.Cmd("filter", "Products", units.Words)) // for everybody
```

Workbooks it holds are asked together in SQL, each by the name it is given; and it can
offer the functions there are, and tell why a result is not known:

```go
answer, err := sheets.Query("SELECT o.Item, o.Units * p.Price FROM orders.Sheet1 o JOIN prices.List p USING (Item)",
    map[string]*sheets.Workbook{"orders": orders, "prices": prices})
for _, f := range sheets.Functions() { fmt.Println(f) } // SUMIFS(sum_range, criteria_range1, criteria1, ...)
why, from := book.Why(place)                            // and the cell that comes from
```

A file another program wrote may hold formulas without results. `Settle` works them out
once, in the time given, and leaves the rest out for good, so that nobody who looks later
waits for them:

```go
second := sheets.WithTime(context.Background(), time.Second)
book, err = sheets.Within(second, book.Settle)
```

A `.csv` file is written again the way it was, every row left alone to the byte.

A typed cell is answered in 30 to 50 ms in a workbook of 44,000 formulas.
Each change says where every cell went (`Change.Way`), and `View` gives what is
needed to draw a sheet. Nothing touches the disk, and there is no process beside
the program's own. All of it is in the package's
documentation: `go doc -all github.com/eemax/sheets`.

## The house style

`sheets fmt` throws away existing cell formatting and rebuilds it from the
contents:

- a dark header row with filter buttons, frozen in place; labels
  left-aligned so the buttons (at the right edge) never cover them
- alternate data rows banded light gray, using conditional formatting so
  the banding survives sorting
- thin light borders, gridlines off
- a bold total row with a heavier rule above it
- titles above a table in bold 14 pt
- two-row headers styled as one, group labels centred across their columns
- column widths fitted to their contents, long text wrapped
- number formats chosen per column:
  - integers and decimals: thousands separators, negatives in parentheses
  - currency: whole amounts, or two decimals when there are cents
  - percentages: up to two decimals
  - dates: ISO
  - ids and years: no separators

The `finance` preset adds the banking color code: blue for typed-in
numbers, black for formulas, green for references to other sheets.

Formatting depends only on the cell contents and the recorded styling
(below), so `fmt` is idempotent and `fmt --check` works in CI. Column types
are inferred, and `--as Revenue=currency` overrides them. The choice is
saved in the file, so later runs keep it.

### Styling on request

`style`, `cond` and `view` change what the user asks for on top of the
house style, and record it in the workbook so that `fmt` keeps it: each
entry is a hidden defined name whose range follows inserted and deleted
rows and columns (in Excel too), with what was applied as its comment
(`_sheets.000003` → `Sales!$A$1:$F$1`, "style fill=lightblue bold"). A
recorded freeze moves as its pane does, and settings that are not cells
(gridlines) stay put. Every
`fmt` strips formatting as before, then lays the recorded styling over the
house style; recorded conditional formats stay where they are.
`fmt --reset` drops the record.

- A fill without a text colour gets black or white text, whichever has the
  contrast to read.
- A number format given a table column (`Sales[Revenue]`) reaches its total
  row. Rows added with `write --append` take the look, conditional formats
  and validation of the rows above, as Excel extends a list's formats.
- Conditional format formulas follow inserted and deleted rows and columns,
  as in Excel, and highlights take priority over the banding.
- `style --show` describes cells in the same properties `style` takes, so
  an agent can check a result without rendering it.

Formula columns take the type of what they compute from: `=Units*Price` is
currency when Price is, and `=Start+30` is a date. Divisions and date
differences stay plain numbers.

## Design

- `internal/grid` is a model of a workbook that doesn't depend on any file
  format. Analysis and output only see this model. `internal/book` picks the
  implementation for a file's extension. CSV (`internal/delim`) is read
  straight into the model, and edited through an .xlsx workbook in memory
  that is written back in the file's own dialect: rows and values no edit
  changed are written as they were, byte for byte.
- `internal/xlsx` reads .xlsx with its own streaming XML parser. It is fast
  (`peek` on 20k rows with 20k formulas takes about half a second) and
  sees shared formulas and cached values as stored. Editing and styling go
  through [excelize](https://github.com/qax-os/excelize), with workarounds
  for places where excelize would corrupt or lose data:
  - filled-down formulas are kept when their first cell is overwritten
  - the sheet `dimension` is kept accurate
  - sheet properties are restored after adding a filter
  - formatting is stripped only from cells that actually carry a style, so
    a stray value at row 1,000,000 doesn't make `fmt` touch a million rows
  - Excel tables are found even when their path is absolute, which openpyxl
    writes. Their ranges follow moved and appended rows, and their totals
    rows and column names (which Excel requires to match the header cells)
    are kept right. Formulas naming a renamed column follow it, as in
    Excel. excelize skips such tables and resets totals rows.
  - chart ranges follow inserted and deleted rows and columns, and rows
    appended to their table
  - renaming a sheet updates formulas, chart series and pivot sources, not
    just names
  - deleting rows or columns turns references into them into `#REF!` (as
    Excel does) instead of pointing them at the neighbouring cells
  - moving rows keeps the namespace declarations of chart drawings, which
    excelize drops
  - notes move with their cells (excelize leaves them behind), comment
    threads from Excel 365 too; notes parts named otherwise than excelize
    expects (openpyxl's) are renamed first, and each drawing keeps one note
    shape per note
  - error values typed into cells (`#N/A`) stay error values when copied,
    moved or sorted
  - conditional formats are never handed to excelize, which moves them
    wrongly when rows go (a range losing its first row slides onto the
    header) and has no fast way to remove one. They are taken out of the
    sheets when a file is opened, kept with the ones the session adds, and
    written back when saving; data validations are taken off around each
    row or column edit. Both move as in Excel: a range keeps its cells, and
    its formulas, written for its first cell, are rewritten for the cell
    that becomes first. Excel 2010 data bars keep their extension.
  - a value written into a cell that merged cells hide is refused, where
    excelize would write it over the merge's first cell
  - dynamic arrays get the cell metadata Excel 365 expects
- Formula results: a file `sheets` saves never stores a stale result, or
  a wrong one. When saving, it follows the dependencies from every changed
  cell, and from rows, columns or sheets that moved, and recomputes each
  formula reached with its own calculator (`internal/engine`), so pandas,
  previews and other tools read what Excel would show.
  - The engine follows Excel's rules: typed values (numbers, text, logical
    values, errors, references, arrays), Excel's coercions and operator
    precedence, implicit intersection in plain formulas and array
    evaluation in array formulas, Excel's quirks (DATEDIF, 1900 as a leap
    year, SUBTOTAL skipping subtotals). It computes about 270 functions,
    table references, LET and LAMBDA.
  - It is checked against Excel itself: over the 68,281 formulas of 800
    Excel-saved workbooks from SpreadsheetBench, it gives the result Excel
    stored for 99.8% of those it computes. Most of the rest are TEXT
    writing month names, which Excel writes in its own language.
    `SHEETS_CALC_CORPUS=dir go test ./internal/xlsx -run TestEngineCorpus`
    runs the comparison.
  - What it cannot compute is unknown, never guessed, and so is everything
    reading it: links to other workbooks, the functions it lacks (CELL,
    statistical distributions, ...), and results depending on
    Excel's language setting. Text reads as a number or date only when
    every Excel language reads it alike (digits, `12%`, `1E3`, ISO dates
    and times); `1,200`, `03/05/2026` or `May 2026` make the result
    unknown. Such a formula loses its stored result, and Excel computes it
    on open.
  - A result is trusted only when it is free of circular references and
    agrees with every result Excel stored on the way; a formula the engine
    can't evaluate, whose stored result still holds, stands at that result
    for what reads it. Links to other workbooks keep their results.
  - Charts drawing changed cells drop their cached copy of the data. The
    file is still flagged for Excel to recalculate. A fingerprint stamp
    tells `sheets` itself that the stored results are current; an edit by
    another tool voids the stamp.
- `internal/analyze` finds the structure: blocks of cells, titles, header
  and total rows, sections of reports (heading rows, and blocks carrying a
  table on under its header), column profiles, and formula patterns
  (`=D{r}-E{r}`).

## Reporting a fault

When something in sheets itself goes wrong, it says so and prints a few lines to
paste into an [issue](https://github.com/eemax/sheets/issues/new): the version, the
system, the command with its flags but none of their values, and the place in the
code. They hold no path, value, formula, sheet or column name. Nothing is sent.
For a wrong result or a damaged file there are no such lines: say what you ran
and what Excel shows.

A small made-up file that shows it helps most, and never send a real one:

```bash
printf 'Name\tUnits\nAnn\t5\nBo\t=B2*2\n' | sheets write small.xlsx Data!A1
sheets sort small.xlsx Data Units    # the command that goes wrong
```

Start with the kinds of cell your file has where it goes wrong (a date, a merged
cell, a table, a filter), and take away what is not needed for it to happen. If it
takes your own file, make a copy, replace its names and numbers, and check that it
still goes wrong.

## Limitations

- Strict workbooks (saved as "Strict Open XML") are read, not edited: save them as
  a regular .xlsx in Excel first.
- Undo restores a version only with proof that it is the one. Entries of an early
  sheets that hold no checksum may have none, and stay listed as not restorable.
- Saving has not been tried on network disks (SMB, NFS). On a FAT32 disk one save
  was seen to hang in the system's call that swaps two files; it did not happen again.
- .xlsx, .xlsm, .csv and .tsv. Legacy .xls and .ods are not read.
- `fmt` leaves merged cells alone. Excel tables (Insert › Table) keep their
  own style; `fmt` only sets their number formats and widths.
- Custom row heights from other tools are kept.
- Charts, pivot tables and images are kept. What names a cell in
  them follows every edit; the whole list, with the few places that stay and
  why, is [docs/what-follows.md](docs/what-follows.md).
- Rows go in and out of an Excel table with `rows`, columns with
  `cols insert 'Table[New]'` and `cols delete 'Table[Units]'`.
- `render` approximates Excel: other fonts stand in for Calibri, and
  conditional formats other than banding and Excel table styles are not
  drawn.
- `do` shares an editor across compatible edits. Reads, recalculation and
  structural changes can require intermediate saves in memory. Use one
  range for many cells when possible.
- Styling, column edits, sheet edits and range operations load the whole
  workbook into excelize: several seconds and about 2.5 GB for a
  200,000-row sheet. Value and row edits stream (see Large files).

## Development

```bash
go test ./...
go test ./cmd/sheets -update                     # rewrite expected CLI output in cmd/sheets/testdata
STREAM_ROUNDS=500 go test ./internal/xlsx -run TestStreamMatchesFullRandom   # a longer comparison of the two editors
go run ./cmd/sheets skill --install --dir skills  # after changing the guide: regenerate skills/sheets
```

End-to-end CLI tests are [testscript](https://pkg.go.dev/github.com/rogpeppe/go-internal/testscript)
files in `cmd/sheets/testdata`. `internal/xlsx/testdata` holds workbooks
made by openpyxl and XlsxWriter (see `scripts/fixtures.py`), so tests cover
files from other producers.

`scripts/excel-check.sh` builds a set of workbooks and a checklist for a
manual look in real Excel. That's the one check the test suite can't do.

[docs/deferred.md](docs/deferred.md) lists work we chose not to do yet, and
why.
