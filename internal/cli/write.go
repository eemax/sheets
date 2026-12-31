package cli

import (
	"bytes"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
)

type writeResult struct {
	File         string            `json:"file"`
	Sheet        string            `json:"sheet"`
	Range        string            `json:"range"`
	Rows         int               `json:"rows"`
	Cols         int               `json:"cols"`
	CreatedFile  bool              `json:"created_file,omitempty"`
	CreatedSheet bool              `json:"created_sheet,omitempty"`
	Types        map[string]string `json:"types,omitempty"`
	Table        string            `json:"table,omitempty"` // the one rows were added to, where the sheet holds several
	Note         string            `json:"note,omitempty"`
	Filled       []string          `json:"filled,omitempty"` // formula columns filled into appended rows: "E =B{r}*C{r}"
	Formulas     *formulaReport    `json:"formulas,omitempty"`
	Warnings     []string          `json:"warnings,omitempty"`
	kept         []string          // warnings on texts among numbers
	written      []cellRef         // formulas written, reported once saved
	same         bool              // every input was already there
	appended     bool              // rows went below existing data
	at           grid.Range        // Range, and the columns filled beside it
	cols         []int             // the column each of the input's went to
}

// put notes where a command that chooses it put its rows; holds is what they
// are, when they may be others another time.
func (a *app) put(ed book.Editor, res *writeResult, holds string) {
	sh := ed.Workbook().Sheet(res.Sheet)
	if a.session == nil || sh == nil || res.Rows == 0 {
		return
	}
	w := xlsx.Went{LineOp: xlsx.LineOp{Sheet: sh.Name, Src: res.at}, Put: true, Holds: holds, Into: res.cols}
	w.Beside(sh)
	a.session.went = append(a.session.went, w)
}

// saved completes the result after saving: the formula results the file
// stores, and the editor's warnings.
func (res *writeResult) saved(ed book.Editor) {
	res.Formulas = evaluateFormulas(ed, res.written, false)
	res.Warnings = append(ed.Warnings(), res.kept...)
}

const newSheetHelp = `A missing sheet is added unless its name looks like a typo.
Check the spelling or use sheets sheet add first.`

func (a *app) writeCmd() *cobra.Command {
	var (
		from, inFile      string
		clear, appendRows bool
		raw               bool
	)
	cmd := &cobra.Command{
		Use:   "write <file> [sheet!cell]",
		Short: "Write TSV, CSV or JSON from stdin into a sheet",
		Long: `Write a block of values read from stdin (or -i file) starting at the given
cell (default A1 of the first sheet). A missing file is created.
` + newSheetHelp + `

Input is TSV, CSV, or JSON (an array of arrays, or an array of objects whose
keys become the header row); the format is detected unless --from is given. A blank line is an
empty row.

Values are typed: 2026-07-01 is a date, 12.5% a percentage, $1,200 currency,
=SUM(A1:A9) a formula, TRUE a boolean. Ids (007, long digit strings,
12E5) stay text. Prefix a value with ' or pass --raw to keep any as text.

In formulas, {r} stands for the row the value lands on, so the patterns
'sheets peek' prints can be written back: =C{r}*D{r} on row 7 becomes
=C7*D7. {r-1} and {r+1} work too.

--append takes rows without headers. A first row matching the table headers
maps columns by name and is skipped. Give an Excel table name, a sheet or
a cell in the table. Ambiguous targets list the choices.

A range instead of a cell must be the size of the block (whole columns, its
width).`,
		Args: cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, args []string) error {
			var r io.Reader = a.stdin
			if inFile != "" {
				f, err := a.readFile(inFile)
				if err != nil {
					return err
				}
				r = bytes.NewReader(f)
			} else if f, ok := a.stdin.(*os.File); ok && isTerminal(f) {
				return errors.New("no input: pipe data on stdin or pass -i <file>")
			}
			rows, keys, err := input.Table(r, from, raw)
			if err != nil {
				return err
			}
			for appendRows && len(rows) > 1 && !slices.ContainsFunc(rows[0], func(v input.Value) bool { return !v.IsEmpty() }) {
				rows = rows[1:] // blank lines before the first row are no rows of a table
			}
			if len(rows) > 0 && !slices.ContainsFunc(rows, func(r []input.Value) bool { return len(r) > 0 }) {
				return errors.New("the input's rows hold no values")
			}
			if len(rows) == 0 {
				if a.batch {
					// In a batch, stdin is the script: the rows come from -i
					// or a here-document on the line.
					return errors.New("no input rows: in a batch, give them with -i <file>, or after the line as a here-document (write Sales!A1 <<END, the rows, END)")
				}
				return errors.New("no input rows")
			}
			if clear && appendRows {
				return errors.New("--clear and --append contradict each other; pick one")
			}
			ref := ""
			if len(args) > 1 {
				ref = args[1]
			}
			if err := a.claimFor(cmd, args); err != nil {
				return err
			}
			ed, err := a.lineEditor(args[0], true)
			if err != nil {
				return err
			}
			defer ed.Close()
			first := maybeNames
			if keys {
				first = allNames
			}
			res, err := a.writeRows(ed, args[0], ref, rows, clear, appendRows, first, nil)
			if err != nil {
				return err
			}
			if err := a.saveRange(args[0], ed, res.same); err != nil {
				return err
			}

			if res.appended {
				a.put(ed, res, "")
			}
			res.saved(ed)
			if a.json {
				return a.printJSON(res)
			}
			a.printDryRun()
			a.printWrite(res)
			return nil
		},
	}
	f := cmd.Flags()
	f.StringVar(&from, "from", "auto", "input format: auto, tsv, csv or json")
	f.StringVarP(&inFile, "input", "i", "", "read input from this file instead of stdin")
	f.StringVarP(&inFile, "file", "f", "", "--input, by the name do has for it")
	f.MarkHidden("file")
	f.BoolVar(&clear, "clear", false, "empty the sheet before writing")
	f.BoolVar(&appendRows, "append", false, "add the rows to a table of the sheet, or to the Excel table named")
	f.BoolVar(&raw, "raw", false, "write every value as text")
	return cmd
}

// sheetFor resolves the sheet and anchor cell of a write target.
func sheetFor(ed book.Editor, file, ref string) (name string, created bool, anchor *grid.Range, err error) {
	wb := ed.Workbook()
	r, err := grid.ParseRef(ref, wb.HasSheet)
	if err != nil {
		return "", false, nil, err
	}
	name = r.Sheet
	if name == "" {
		if s := wb.FirstVisible(); s != nil {
			name = s.Name
		} else {
			name = "Sheet1"
		}
	}
	name, created, err = writeSheet(ed, file, name, r.Range)
	return name, created, r.Range, err
}

// writeSheet is where writing to cells can make a sheet. A likely slip
// needs an explicit sheet add, never a guess at which sheet to change.
func writeSheet(ed book.Editor, file, name string, cells *grid.Range) (string, bool, error) {
	wb := ed.Workbook()
	if !wb.HasSheet(name) && wb.Format != "csv" {
		if isWorkbookPath(name) {
			return "", false, fmt.Errorf("%q would be a new sheet of that name, not a file: give the name of a sheet (sheets sheet add makes one of any name); nothing was written", name)
		}
		if err := xlsx.CheckNewSheetName(name); err != nil {
			return "", false, err
		}
		if near := grid.Nearest(name, wb.SheetNames()); near != "" {
			return "", false, &sheetSlip{file, name, near, cells}
		}
	}
	return ed.EnsureSheet(name)
}

type sheetSlip struct {
	file, name, near string
	cells            *grid.Range
}

func (s *sheetSlip) add() string {
	args := shellQuote(s.file) + " " + shellQuote(s.name)
	if strings.HasPrefix(s.file, "-") || strings.HasPrefix(s.name, "-") {
		args = "-- " + args
	}
	return "sheets sheet add " + args
}

func (s *sheetSlip) Error() string {
	target := shellQuote(s.near)
	if s.cells != nil {
		target = cliRef(s.near, *s.cells)
	}
	return fmt.Sprintf("no sheet %s: did you mean %s? Use %s, or first run %s",
		grid.QuoteSheet(s.name), grid.QuoteSheet(s.near), target, s.add())
}

// firstRow is what the first row of the input is, which an append matches to
// the table's columns.
type firstRow int

const (
	noNames    firstRow = iota // values
	maybeNames                 // names where they are the table's, else values
	allNames                   // names, the keys of records: never values
)

// writeRows writes rows at ref, or adds them to a table. into is the table of the sheet to
// append to, nil to find the one meant.
func (a *app) writeRows(ed book.Editor, file, ref string, rows [][]input.Value, clear, appendRows bool, first firstRow, into *listed) (*writeResult, error) {
	named, sure := "", false // the Excel table ref names, and not a sheet
	if appendRows && into == nil {
		on, table, plain, err := called(ed.Workbook(), ref)
		if err != nil {
			return nil, err
		}
		if table != "" {
			if s := ed.Workbook().Sheet(ref); s != nil && plain && !strings.EqualFold(s.Name, on) {
				return nil, fmt.Errorf("--append: %s is a sheet, and an Excel table on %s: give %s for the table, or %s for the sheet; nothing was written",
					s.Name, grid.QuoteSheet(on), shellQuote(table+"[#All]"), shellQuote(grid.QuoteSheet(s.Name)+"!A1"))
			} else {
				sure = s == nil
			}
			ref, named = grid.QuoteSheet(on), table
		}
	}
	sheet, created, anchor, err := sheetFor(ed, file, ref)
	if err != nil {
		return nil, err
	}
	res := &writeResult{File: file, Sheet: sheet, CreatedFile: ed.Created(), CreatedSheet: created && !ed.Created()}
	wb := ed.Workbook()
	s := wb.Sheet(sheet)
	row0, col0 := 1, 1
	if anchor != nil {
		row0, col0 = anchor.R1, anchor.C1
	}
	width := 0
	for _, r := range rows {
		width = max(width, len(r))
	}
	cols := make([]int, width) // input column → sheet column
	for i := range cols {
		cols[i] = col0 + i
	}
	if err := fits(sheet, anchor, len(rows), width); err != nil && !appendRows {
		return nil, err
	}
	skipped := 0                          // input rows consumed as a header
	var totals func() ([]cellRef, error)  // extends a total row over appended rows
	totalRow, sums := 0, map[int]string{} // that row, before, and its formulas as they are now
	var appendTo *analyze.Region          // the table rows are appended to
	var inserted func(string) string      // a formula of the sheet once rows are put in for them; nil when none are
	if clear {
		if err := ed.Clear(sheet); err != nil {
			return nil, err
		}
	} else if appendRows {
		if used := s.Used(); !used.Empty() {
			row0 = used.R2 + 1
			res.appended = true
			var mapped []int
			if into == nil {
				if into, mapped, err = appendList(wb, s, anchor, named, sure, rows, first); err != nil {
					return nil, err
				}
			}
			if into == nil && anchor != nil && !strings.Contains(ref, "!") && len(s.Tables) > 0 {
				return nil, fmt.Errorf("--append: %s is a cell outside the tables. Give a table name from sheets info, or %s to append in that column", ref, shellQuote(grid.FormatRef(sheet, *anchor)))
			}
			if into != nil && into.several && !sure {
				res.Table = into.String()
			}
			var table *analyze.Region
			filled := used.R2 // the last row in use, in its columns
			if into != nil {
				table = &into.Region
				appendTo = table
				filled = lastFilled(s, table.Range.C1, table.Range.C2)
				row0 = filled + 1
			}
			if anchor == nil {
				col0 = used.C1
				if table != nil {
					col0 = table.Range.C1
				}
				for i := range cols {
					cols[i] = col0 + i
				}
			}
			if mapped != nil {
				cols = mapped
				if first := slices.Min(mapped); anchor != nil && anchor.C1 > 1 && anchor.C1 != first {
					return nil, fmt.Errorf("%s: the input's header names columns from %s on: leave out the cell, or the header row", grid.FormatRef(sheet, *anchor), grid.ColName(first))
				}
				rows = rows[1:]
				skipped = 1
				if len(rows) == 0 {
					return nil, errors.New("input has a header row but no data rows")
				}
			}
			// Append to the table, not below whatever follows it: above its
			// total row (whose sums then grow to cover the new rows), or
			// pushing notes below it down.
			if table != nil {
				at := 0
				if table.TotalRow > 0 {
					at = table.TotalRow
				} else if table.Range.R2 < filled {
					at = table.Range.R2 + 1
				}
				if at > 0 {
					row0 = at
				}
				if err := clearBeside(s, table.Range, row0, len(rows), cols); err != nil {
					return nil, err
				}
				if at > 0 {
					n := len(rows)
					below, left := table.Extent(nil).Below(s)
					alone, err := insertTableRows(ed, wb, s, table.Range, at, n)
					if err != nil {
						return nil, err
					}
					inserted = func(f string) string { return formula.InsertLines(f, sheet, sheet, false, at, n) }
					res.Note = "inserted below the table, moving what follows it down"
					if table.TotalRow > 0 {
						res.Note = aboveTotals
					}
					if alone {
						inserted = func(f string) string {
							return formula.InsertCellsDown(f, sheet, sheet, table.Range.C1, table.Range.C2, at, n)
						}
						res.Note += fmt.Sprintf("; only columns %s:%s moved, not what stands beside them", grid.ColName(table.Range.C1), grid.ColName(table.Range.C2))
					}
					if left > 0 {
						res.kept = append(res.kept, fmt.Sprintf("the table ended at row %d, before %s (%s with data). To write after that block on the original sheet use %s without --append", table.Range.R2, below, plural(left, "more row"), cliRef(sheet, grid.Range{R1: filled + 1, R2: filled + 1, C1: col0, C2: col0})))
					}
				}
				if table.TotalRow > 0 {
					totalRow = table.TotalRow
					totals = func() ([]cellRef, error) {
						n := len(rows)
						var changed []cellRef
						for col := table.Range.C1; col <= table.Range.C2; col++ {
							f := s.Get(table.TotalRow, col).Formula
							if f == "" {
								continue
							}
							moved := inserted(f)
							grown := formula.ExtendRanges(moved, sheet, sheet, table.Body.R2, table.Body.R2+n)
							sums[col] = grown
							if grown == moved {
								continue
							}
							if err := ed.Set(sheet, table.TotalRow+n, col, input.Value{Formula: grown}); err != nil {
								return nil, err
							}
							changed = append(changed, cellRef{sheet: sheet, row: table.TotalRow + n, col: col})
						}
						return changed, nil
					}
				}
			}
			if table != nil {
				// Its charts and Excel table take in the new rows; after
				// the insertion, which moves what lay below.
				body, n := table.Body, len(rows)
				if row0 <= body.R2 {
					// It ends in empty rows, which these fill: it grows by those
					// they lack, and what ends with the rows filled by all.
					if over := row0 + n - 1 - body.R2; over > 0 {
						ed.ExtendTable(sheet, body, over)
					}
					body.R2 = row0 - 1
				}
				if body.R2 >= body.R1 {
					ed.ExtendTable(sheet, body, n)
				}
			}
			if anchor != nil {
				if anchor.R1 > row0 {
					return nil, fmt.Errorf("%s: --append writes below the last used row, in row %d: give the sheet alone to append there, or leave out --append to write at %s",
						grid.FormatRef(sheet, *anchor), row0, grid.CellName(anchor.R1, anchor.C1))
				}
				if err := fits(sheet, anchor, len(rows), width); err != nil {
					return nil, err
				}
				if anchor.R1 != row0 && anchor.R2 < grid.MaxRows && anchor.Rows()*anchor.Cols() > 1 {
					return nil, fmt.Errorf("%s: --append writes below the last used row, in row %d: give the sheet, or the column to start in (%s)",
						grid.FormatRef(sheet, *anchor), row0, grid.FormatRef(sheet, grid.Range{R1: 1, C1: anchor.C1, R2: 1, C2: anchor.C1}))
				}
			}
		}
	}

	res.same = !clear && !appendRows && !created && !ed.Created() && into == nil
	var formulas []cellRef
	types := map[int]map[string]int{}
	typedFrom := 0
	if len(rows) > 1 && allText(rows[0]) {
		typedFrom = 1 // a header row says nothing about types
	}
	minCol, maxCol := grid.MaxCols, 0
	var check xlsx.EntryCheck
	kept := keptTexts{}
	given := map[[2]int]bool{} // cells the input gives a value
	for i, r := range rows {
		if len(r) > len(cols) {
			return nil, fmt.Errorf("input row %d has %d values but the header names %d columns", i+1+skipped, len(r), len(cols))
		}
		for j, v := range r {
			row, col := row0+i, cols[j]
			if v.Formula != "" {
				v.Formula = formula.FillRow(v.Formula, row)
				f, err := a.sheetTableRefs(ed.Workbook(), v.Formula)
				if err != nil {
					return nil, err
				}
				v.Formula = f
			}
			res.same = res.same && check.Same(ed, sheet, row, col, v)
			if err := ed.Set(sheet, row, col, v); err != nil {
				return nil, err
			}
			kept.add(sheet, row, col, v)
			minCol, maxCol = min(minCol, col), max(maxCol, col)
			if !v.IsEmpty() {
				given[[2]int{row, col}] = true
			}
			if v.Formula != "" {
				formulas = append(formulas, writtenAt(sheet, row, col, v.Formula))
			}
			if i >= typedFrom && !v.IsEmpty() {
				if types[col] == nil {
					types[col] = map[string]int{}
				}
				types[col][valueType(v)]++
			}
		}
	}
	if appendTo != nil {
		filled, cells, err := fillColumns(ed, s, appendTo, row0, len(rows), inserted, given)
		if err != nil {
			return nil, err
		}
		res.Filled = filled
		formulas = append(formulas, cells...)
	}
	if totals != nil {
		changed, err := totals()
		if err != nil {
			return nil, err
		}
		formulas = append(formulas, changed...)
	}
	var missed []string // of the totals, those that leave the new rows out
	if totalRow > 0 {
		new := grid.Range{R1: row0, C1: 1, R2: row0 + len(rows) - 1, C2: grid.MaxCols}
		holds := map[int]bool{}
		for at := range given {
			holds[at[1]] = true
		}
		for _, f := range formulas {
			holds[f.col] = holds[f.col] || new.Contains(f.row, f.col)
		}
		var covers bool
		covers, missed = totalsOver(s, appendTo, sums, new, holds)
		if covers {
			res.Note = strings.Replace(res.Note, aboveTotals, aboveTotals+", whose formulas now cover the new rows", 1)
		}
	}
	res.Rows, res.Cols = len(rows), maxCol-minCol+1
	res.cols = cols
	res.at = grid.Range{R1: row0, C1: minCol, R2: row0 + len(rows) - 1, C2: maxCol}
	res.Range = res.at.String()
	for _, f := range formulas { // those filled in beside are of the rows too
		if f.sheet == sheet && res.at.R1 <= f.row && f.row <= res.at.R2 {
			res.at.C1, res.at.C2 = min(res.at.C1, f.col), max(res.at.C2, f.col)
		}
	}
	res.Types = map[string]string{}
	for col, counts := range types {
		// Whole numbers among decimals are still a decimal column.
		if counts["decimal"] > 0 {
			counts["decimal"] += counts["integer"]
			delete(counts, "integer")
		}
		best, n := "", 0
		for t, c := range counts {
			if c > n || c == n && t < best {
				best, n = t, c
			}
		}
		if best != "text" {
			res.Types[grid.ColName(col)] = best
		}
	}

	res.kept = slices.Concat(res.kept, kept.say(wb), missed)
	res.written = formulas
	return res, nil
}

// fillColumns writes into appended rows the formula of each formula column
// the input leaves empty, as Excel does: a calculated column of an Excel
// table, or a column whose last rows hold one formula filled down (Excel's
// "extend data range formats and formulas" needs it in three of the last
// five rows). s is the sheet as it was before the rows went in; inserted is what
// that did to a formula of the sheet (nil when none were put in).
func fillColumns(ed book.Editor, s *grid.Sheet, table *analyze.Region, row0, n int, inserted func(string) string, given map[[2]int]bool) ([]string, []cellRef, error) {
	var filled []string
	var cells []cellRef
	last := table.Body.R2
	for col := table.Range.C1; col <= table.Range.C2; col++ {
		base := s.Get(last, col).Formula
		calculated := ""
		if t := s.TableAt(grid.Range{R1: last, C1: col, R2: last, C2: col}); t != nil {
			if i := col - t.Range.C1; i < len(t.Calculated) {
				calculated = t.Calculated[i]
			}
		}
		from := last // the row base is written for
		if calculated != "" {
			// The calculated column's formula, from the last row holding
			// it: a row may override it.
			key, _ := formula.Pattern(calculated, table.Body.R1, col)
			base, from = calculated, table.Body.R1
			for r := last; r >= table.Body.R1; r-- {
				if f := s.Get(r, col).Formula; f != "" {
					if k, _ := formula.Pattern(f, r, col); k == key {
						base, from = f, r
						break
					}
				}
			}
		} else if base == "" || !filledDown(s, table.Body, last, col) {
			continue
		}
		if inserted != nil {
			base = inserted(base)
		}
		var wrote bool
		for r := row0; r < row0+n; r++ {
			if given[[2]int{r, col}] {
				continue
			}
			text := formula.Shift(base, r-from, 0)
			text = formula.GrowRanges(text, s.Name, s.Name, table.Body.R1, table.Body.R2, table.Body.R2+n, table.Range.C1, table.Range.C2)
			if err := ed.SetLike(s.Name, r, col, from, input.Value{Formula: text}); err != nil {
				return nil, nil, err
			}
			cells = append(cells, writtenAt(s.Name, r, col, text))
			wrote = true
		}
		if wrote {
			_, shown := formula.Pattern(base, from, col)
			filled = append(filled, grid.ColName(col)+" ="+shown)
		}
	}
	return filled, cells, nil
}

// filledDown tells whether a column's last rows hold one formula filled
// down: three of the last five rows of the body up to row last, or every
// row of a body of two.
func filledDown(s *grid.Sheet, body grid.Range, last, col int) bool {
	key, _ := formula.Pattern(s.Get(last, col).Formula, last, col)
	same := 0
	for r := last; r >= max(body.R1, last-4); r-- {
		if f := s.Get(r, col).Formula; f != "" {
			if k, _ := formula.Pattern(f, r, col); k == key {
				same++
			}
		}
	}
	return same >= 3 || same >= 2 && same == last-body.R1+1
}

// matchHeader maps input columns to sheet columns by header name when the
// first input row consists of the sheet's header labels.
// The header is the table's, the one rows are appended to; without one,
// the last header on the sheet.
func matchHeader(wb *grid.Workbook, s *grid.Sheet, table *analyze.Region, first []input.Value, keys bool) ([]int, bool, error) {
	if !allText(first) {
		return nil, false, nil
	}
	if table != nil && table.HeaderRow == 0 {
		if keys {
			return nil, false, fmt.Errorf("the table in %s has no header row, so the names of the records say nothing there: give the rows as arrays of values, in its columns' order; nothing was written", grid.FormatRef(s.Name, table.Range))
		}
		return nil, false, nil
	}
	header := table
	if header == nil {
		for _, reg := range analyze.Regions(wb, s) {
			if reg.HeaderRow > 0 {
				r := reg
				header = &r
			}
		}
	}
	if header == nil {
		return nil, false, nil
	}
	// Columns match by their full label (Q1 / Units) or, when that is
	// unambiguous, by the header alone (Units).
	byName := map[string]int{}
	plain := map[string][]int{}
	var names []string
	for col := header.Range.C1; col <= header.Range.C2; col++ {
		if full := strings.TrimSpace(analyze.ColumnLabel(wb, s, *header, col)); full != "" {
			byName[strings.ToLower(full)] = col
			names = append(names, full)
		}
		if p := strings.ToLower(strings.TrimSpace(analyze.Label(wb, s, header.HeaderRow, col))); p != "" {
			plain[p] = append(plain[p], col)
		}
	}
	for p, cols := range plain {
		if _, taken := byName[p]; !taken && len(cols) == 1 {
			byName[p] = cols[0]
		}
	}
	cols := make([]int, len(first))
	var unknown []string
	for i, v := range first {
		col, ok := byName[strings.ToLower(strings.TrimSpace(v.Text))]
		if !ok {
			unknown = append(unknown, v.Text)
		}
		cols[i] = col
	}
	if len(unknown) == len(first) {
		if keys && table != nil {
			return nil, false, &noneOf{names: unknown, table: grid.FormatRef(s.Name, table.Range), has: names}
		}
		return nil, false, nil // plain data, not a header
	}
	if len(unknown) > 0 {
		return nil, false, fmt.Errorf("input header has columns the sheet lacks: %s (sheet headers: %s)", strings.Join(unknown, ", "), strings.Join(names, ", "))
	}
	return cols, true, nil
}

// noneOf is that a table has none of the columns records name.
type noneOf struct {
	names []string
	table string
	has   []string
}

func (n *noneOf) Error() string {
	return fmt.Sprintf("the table in %s has none of the records' columns (%s): its own are %s; nothing was written", n.table, strings.Join(n.names, ", "), strings.Join(n.has, ", "))
}

func allText(r []input.Value) bool {
	for _, v := range r {
		if v.Kind != grid.Text || v.Formula != "" {
			return false
		}
	}
	return len(r) > 0
}

func valueType(v input.Value) string {
	switch {
	case v.Formula != "":
		return "formula"
	case v.Kind == grid.Bool:
		return "bool"
	case v.Kind == grid.Error:
		return "error"
	case v.Kind == grid.Text:
		return "text"
	case v.Fmt.Kind != grid.General:
		return v.Fmt.Kind.String()
	case v.Num != math.Trunc(v.Num):
		return "decimal"
	}
	return "integer"
}

func plainValue(c grid.Cell) any {
	switch c.Kind {
	case grid.Number:
		return c.Num
	case grid.Bool:
		return c.Bool
	case grid.Text, grid.Error:
		return c.Text
	}
	return nil
}

func showValue(v any) string {
	switch x := v.(type) {
	case float64:
		return grid.FormatNumber(x)
	case bool:
		if x {
			return "TRUE"
		}
		return "FALSE"
	case string:
		return fmt.Sprintf("%q", grid.Truncate(x, 40))
	}
	return "empty"
}

func (a *app) printWrite(res *writeResult) {
	var notes []string
	if res.CreatedFile {
		notes = append(notes, "new file")
	}
	if res.CreatedSheet {
		notes = append(notes, "new sheet")
	}
	line := fmt.Sprintf("wrote %s × %s to %s", plural(res.Rows, "row"), plural(res.Cols, "col"), grid.QuoteSheet(res.Sheet)+"!"+res.Range)
	if res.Table != "" {
		notes = append(notes, res.Table)
	}
	if len(notes) > 0 {
		line += " (" + strings.Join(notes, ", ") + ")"
	}
	a.say(res.CreatedFile || res.CreatedSheet, "%s\n", line)
	if res.Note != "" {
		a.printf("%s\n", res.Note)
	}
	if len(res.Filled) > 0 {
		a.filled = append(a.filled, filledColumns(strings.Join(res.Filled, ", ")))
		a.say(false, "filled formula columns in the new rows, as Excel does: %s\n", strings.Join(res.Filled, ", "))
	}
	if len(res.Types) > 0 {
		var cols []string
		for c := range res.Types {
			cols = append(cols, c)
		}
		sort.Slice(cols, func(i, j int) bool {
			ci, _ := grid.ColIndex(cols[i])
			cj, _ := grid.ColIndex(cols[j])
			return ci < cj
		})
		var parts []string
		for _, c := range cols {
			parts = append(parts, c+" "+res.Types[c])
		}
		a.say(false, "types: %s\n", firstColumns(parts))
	}
	a.printFormulaReport(res.Formulas)
	a.printWarnings(res.Warnings)
	// fmt restyles the sheet in the house style: right for a sheet this
	// write made, not for rows added to someone's formatted sheet.
	switch kind, _ := book.FormatOf(res.File); {
	case kind == "csv" || res.appended:
		a.hint("sheets peek %s", shellQuote(res.File))
	case res.Formulas == nil || len(res.Formulas.Errors) == 0:
		a.hint("sheets fmt %s", shellQuote(res.File))
	}
}
