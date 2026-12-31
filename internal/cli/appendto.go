package cli

import (
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// Which table appended rows go to, and how room is made for them: in the
// table's own columns where something stands beside it, as Excel does.

// listed is a table rows can be appended to.
type listed struct {
	analyze.Region
	excel   string // its name, for an Excel table
	several bool   // the sheet holds others
}

func (l *listed) String() string {
	if l.excel != "" {
		return "Excel table " + l.excel
	}
	return "the table in " + l.Range.String()
}

// lists are the tables of a sheet, Excel's and others, top to bottom.
func lists(wb *grid.Workbook, s *grid.Sheet) []listed {
	var out []listed
	for _, reg := range analyze.Regions(wb, s) {
		t := s.TableAt(reg.Range)
		if t == nil || t.Range != reg.Range {
			if reg.IsTable() {
				out = append(out, listed{Region: reg})
			}
			continue
		}
		if !reg.IsTable() || t.Headless {
			// A table of empty rows, or of headers that do not look it: Excel
			// says what it is.
			reg.HeaderRow, reg.TotalRow = t.Range.R1, 0
			if t.Headless {
				reg.HeaderRow = 0
			}
			if t.Totals > 0 {
				reg.TotalRow = t.Range.R2
			}
			reg.GroupRow, reg.Heading, reg.TitleRows = 0, 0, 0
			reg.Body = t.Range
			reg.Body.R2 -= t.Totals
			if !t.Headless {
				reg.Body.R1++
			}
		}
		out = append(out, listed{Region: reg, excel: t.Name})
	}
	for i := range out {
		out[i].several = len(out) > 1
	}
	return out
}

// called finds the Excel table an append names in place of a sheet: Sales, or
// Sales[#All] where a sheet has the name too.
func called(wb *grid.Workbook, ref string) (sheet, table string, plain bool, err error) {
	name, inner, bracket := strings.Cut(ref, "[")
	inner = strings.TrimSpace(inner)
	for _, s := range wb.Sheets {
		for _, t := range s.Tables {
			if !strings.EqualFold(t.Name, name) {
				continue
			}
			if bracket && !strings.EqualFold(inner, "#All]") && !strings.EqualFold(inner, "#Data]") && inner != "]" {
				give := t.Name
				if wb.Sheet(name) != nil {
					give += "[#All]"
				}
				return "", "", false, fmt.Errorf("--append: rows go to a table, not to a part of it: give %s in place of %s; nothing was written", shellQuote(give), ref)
			}
			return s.Name, t.Name, !bracket, nil
		}
	}
	return "", "", false, nil
}

// appendList chooses the table an append means, nil for none, and maps the
// input's columns to its own when the first row names them. named is an Excel
// table that was named; sure, that it was not its sheet that was meant.
func appendList(wb *grid.Workbook, s *grid.Sheet, anchor *grid.Range, named string, sure bool, rows [][]input.Value, first firstRow) (*listed, []int, error) {
	all := lists(wb, s)
	match := func(l *listed) ([]int, bool, error) {
		if first == noNames {
			return nil, false, nil
		}
		var reg *analyze.Region
		if l != nil {
			reg = &l.Region
		}
		return matchHeader(wb, s, reg, rows[0], first == allNames)
	}
	only := func(l *listed) (*listed, []int, error) {
		cols, ok, err := match(l)
		if err != nil || !ok {
			return l, nil, err
		}
		return l, cols, nil
	}
	var its *listed
	for i := range all {
		if all[i].excel != "" && strings.EqualFold(all[i].excel, named) {
			its = &all[i]
		}
	}
	switch {
	case its != nil && sure:
		return only(its)
	case len(all) == 0:
		return only(nil)
	case len(all) == 1 && anchor == nil:
		return only(&all[0])
	}
	among := all
	if anchor != nil {
		var held, over []listed
		for _, l := range all {
			switch r := l.Range; {
			case anchor.C1 < r.C1 || anchor.C1 > r.C2:
			case anchor.R1 >= r.R1 && anchor.R1 <= r.R2+1:
				held = append(held, l)
			case anchor.R1 == 1 || r.R2 < anchor.R1:
				over = append(over, l)
			}
		}
		if among = held; len(among) == 0 {
			among = over
			if anchor.R1 > 1 && len(over) > 1 { // the one right above
				among = []listed{slices.MaxFunc(over, func(a, b listed) int { return a.Range.R2 - b.Range.R2 })}
			}
		}
		switch len(among) {
		case 0:
			return nil, nil, nil // a new block, below everything
		case 1:
			return only(&among[0])
		}
	}
	// By the names the input begins with.
	var fits []*listed
	var maps [][]int
	var wrong error
	var lacks []*noneOf // tables with none of the records' columns
	for i := range among {
		cols, ok, err := match(&among[i])
		if ok {
			fits, maps = append(fits, &among[i]), append(maps, cols)
		} else if n := (*noneOf)(nil); errors.As(err, &n) {
			lacks = append(lacks, n)
		} else if err != nil {
			wrong = errors.Join(wrong, err)
		}
	}
	if len(fits) == 1 {
		return fits[0], maps[0], nil
	}
	if len(fits) == 0 && wrong != nil {
		return nil, nil, wrong
	}
	if len(fits) == 0 && len(lacks) > 0 {
		return nil, nil, noneHas(s, lacks)
	}
	if i := slices.Index(fits, its); its != nil && i >= 0 {
		return its, maps[i], nil
	}
	if len(fits) == 0 {
		if its != nil {
			return its, nil, nil
		}
		width := 0
		for _, r := range rows {
			width = max(width, len(r))
		}
		for i := range among {
			if width <= among[i].Range.Cols() {
				fits = append(fits, &among[i])
			}
		}
		switch len(fits) {
		case 1:
			return fits[0], nil, nil
		case 0: // wider than all of them
			for i := range among {
				fits = append(fits, &among[i])
			}
		}
	}
	return nil, nil, whichList(wb, s, fits)
}

// noneHas refuses records none of whose columns any table has.
func noneHas(s *grid.Sheet, lacks []*noneOf) error {
	const most = 6
	var has []string
	for _, n := range lacks[:min(len(lacks), most)] {
		has = append(has, n.table+" has "+strings.Join(n.has, ", "))
	}
	if n := len(lacks); n > most {
		has = append(has, fmt.Sprintf("… %d more", n-most))
	}
	return fmt.Errorf("--append: no table of %s has the records' columns (%s): %s; nothing was written",
		grid.QuoteSheet(s.Name), strings.Join(lacks[0].names, ", "), strings.Join(has, "; "))
}

// whichList refuses an append that could mean several tables.
func whichList(wb *grid.Workbook, s *grid.Sheet, fits []*listed) error {
	var where, give []string
	for _, l := range fits {
		at := grid.FormatRef(s.Name, grid.Range{R1: l.Range.R1, C1: l.Range.C1, R2: l.Range.R1, C2: l.Range.C1})
		name := l.excel
		if name != "" {
			where = append(where, fmt.Sprintf("Excel table %s (%s)", name, l.Range))
			if other := wb.Sheet(name); other != nil && other.Name != s.Name {
				name += "[#All]"
			}
			give = append(give, name)
			continue
		}
		where = append(where, l.Range.String())
		give = append(give, at)
	}
	const most = 6
	if n := len(where); n > most {
		where = append(where[:most:most], fmt.Sprintf("… %d more", n-most))
		give = give[:most]
	}
	for i, g := range give {
		give[i] = shellQuote(g)
	}
	return fmt.Errorf("--append: %s holds several tables, and which one these rows are for is not clear: %s; nothing was written. Name the one meant in place of the sheet (%s), or begin the rows with column names only it has",
		grid.QuoteSheet(s.Name), strings.Join(where, ", "), strings.Join(give, " or "))
}

// around is what stands beside a table when rows at or below one of its rows
// move.
type around struct {
	parted bool // moving whole rows would part or push what stands beside it
	beside bool // something stands beside it, and something would move with it
	read   bool // something reads cells beside it, which whole rows would move
	cut    *grid.Range
}

// besideRows looks at what is outside the columns of a table when its rows
// from at on move.
func besideRows(wb *grid.Workbook, s *grid.Sheet, all grid.Range, at int) around {
	var out around
	used := s.Used()
	for _, t := range s.Tables {
		used = used.Union(t.Range)
	}
	if used.C1 >= all.C1 && used.C2 <= all.C2 {
		return out
	}
	holds := func(r1, r2 int) bool {
		if r1 > r2 {
			return false
		}
		sides := []grid.Range{{R1: r1, C1: 1, R2: r2, C2: all.C1 - 1}, {R1: r1, C1: all.C2 + 1, R2: r2, C2: grid.MaxCols}}
		for _, side := range sides {
			if side.C1 > side.C2 {
				continue
			}
			if s.TableAt(side) != nil && s.TableAt(side).Range.Intersect(all).Empty() {
				return true
			}
			found := false
			s.Each(side, func(int, int, *grid.Cell) { found = true })
			for _, n := range s.Notes {
				found = found || side.Contains(n.Row, n.Col)
			}
			if found {
				return true
			}
		}
		return false
	}
	if !holds(at, used.R2) {
		return out
	}
	out.parted = holds(at, all.R2) || // beside the rows that move
		holds(at-1, at-1) && holds(at, at+1) || holds(at-2, at-1) && holds(at, at) // a block that spans them, a row of it blank
	for _, t := range s.Tables {
		if t.Range.R1 < at && at <= t.Range.R2 && t.Range.Intersect(all).Empty() {
			out.parted = true
		}
	}
	out.beside = out.parted || holds(all.R1, at-1)
	for _, r := range analyze.Regions(wb, s) {
		if r.Range.R2 >= at && r.Range != all && r.Range.C1 <= all.C2 && r.Range.C2 >= all.C1 && (r.Range.C1 < all.C1 || r.Range.C2 > all.C2) {
			out.cut = &r.Range
			break
		}
	}
	return out
}

// readBy looks for what reads cells beside the table, empty ones too: whole
// rows would have it read others.
func (o around) readBy(ed book.Editor, sheet string, all grid.Range, at int) around {
	if !o.parted && ed.ReadsBeside(sheet, all, at) {
		o.beside, o.parted, o.read = true, true, true
	}
	return o
}

// moveRows makes room in a table, or takes rows out of it: whole does it with
// the sheet's rows, own in the table's columns alone. It tells which it was.
// Whole rows do where nothing stands beside the table; where they would part
// what does, and the table's cells alone cannot move, it refuses.
func (o around) moveRows(what string, all grid.Range, whole, own func() error) (alone bool, err error) {
	switch {
	case !o.beside && !o.parted, o.cut != nil && !o.parted:
		return false, whole()
	case o.cut != nil && o.read:
		return false, fmt.Errorf("%s moves the cells below it, in columns %s:%s, and that would cut through what is in %s, while whole rows would move cells beside the table that a formula, name, rule or chart reads; nothing was changed. Move one of them out of the way first (sheets move)",
			what, grid.ColName(all.C1), grid.ColName(all.C2), o.cut)
	case o.cut != nil:
		return false, fmt.Errorf("%s moves the cells below it, in columns %s:%s, and that would cut through what is in %s, while whole rows would part what stands beside the table; nothing was changed. Move one of them out of the way first (sheets move)",
			what, grid.ColName(all.C1), grid.ColName(all.C2), o.cut)
	}
	err = own()
	var refused *xlsx.Refused
	if errors.As(err, &refused) && !o.parted {
		return false, whole()
	}
	return err == nil, err
}

// insertTableRows puts n empty rows in before row at of a table.
func insertTableRows(ed book.Editor, wb *grid.Workbook, s *grid.Sheet, all grid.Range, at, n int) (bool, error) {
	return besideRows(wb, s, all, at).readBy(ed, s.Name, all, at).moveRows("adding rows to the table in "+all.String(), all,
		func() error { return ed.InsertRows(s.Name, at, n) },
		func() error { return ed.InsertTableRows(s.Name, all, at, n) })
}

// deleteTableRows takes data rows from..to out of a table, whatever is on the
// sheet: a drawing or a rule may stand beside it where no cell holds a value.
// It tells whether cells stood there, and stayed.
func deleteTableRows(ed book.Editor, wb *grid.Workbook, s *grid.Sheet, all grid.Range, from, to int) (bool, error) {
	o := besideRows(wb, s, all, from).readBy(ed, s.Name, all, from)
	cells := o.beside
	o.beside = true
	alone, err := o.moveRows("deleting rows of the table in "+all.String(), all,
		func() error { return ed.DeleteRows(s.Name, from, to) },
		func() error { return ed.DeleteTableRows(s.Name, all, from, to) })
	return alone && cells, err
}

// lastFilled is the last row holding something in columns c1..c2.
func lastFilled(s *grid.Sheet, c1, c2 int) int {
	for r := s.Used().R2; r > 0; r-- {
		for c := c1; c <= min(c2, s.RowLen(r)); c++ {
			if x := s.At(r, c); x != nil && !x.IsEmpty() {
				return r
			}
		}
	}
	return 0
}

const aboveTotals = "inserted above the total row"

// totalsOver tells what became of a total row under rows put in, new: whether a formula of
// it takes them in, and which of its totals over a column that holds something there do
// not: a number typed in, or a formula of other cells of the table. s is the sheet as it
// was, sums that row's formulas now.
func totalsOver(s *grid.Sheet, table *analyze.Region, sums map[int]string, new grid.Range, holds map[int]bool) (covers bool, missed []string) {
	now := table.TotalRow + new.Rows()
	at := func(col int) string { return grid.QuoteSheet(s.Name) + "!" + grid.CellName(now, col) }
	for col := table.Range.C1; col <= table.Range.C2; col++ {
		f := sums[col]
		if f == "" {
			if c := s.Get(table.TotalRow, col); c.Kind == grid.Number && c.Formula == "" && holds[col] {
				rows := grid.Range{R1: table.Body.R1, C1: col, R2: now - 1, C2: col}
				missed = append(missed, fmt.Sprintf("%s: the total %s is typed in, and does not count the new rows; a formula would (=SUM(%s))", at(col), grid.FormatNumber(c.Num), rows))
			}
			continue
		}
		reads, over := false, strings.Contains(f, "[") // a column of the table by its name
		for _, r := range formula.Refs(f) {
			if r.Sheet != "" && !strings.EqualFold(r.Sheet, s.Name) {
				continue
			}
			over = over || r.Range.R1 <= new.R1 && r.Range.R2 >= new.R2
			reads = reads || r.Range.R2 >= table.Body.R1 && r.Range.R1 < now
		}
		covers = covers || over
		if reads && !over && holds[col] {
			missed = append(missed, fmt.Sprintf("%s: the total's formula does not take in the new rows: =%s", at(col), grid.Truncate(f, 80)))
		}
	}
	return covers, missed
}

// clearBeside refuses rows wider than their table where they would be written
// over what stands beside it, or right below another table, which would take
// them in.
func clearBeside(s *grid.Sheet, all grid.Range, row, n int, cols []int) error {
	for _, c := range cols {
		if c >= all.C1 && c <= all.C2 {
			continue
		}
		for r := row; r < row+n; r++ {
			if x := s.At(r, c); x != nil && !x.IsEmpty() || s.TableAt(grid.Range{R1: r - 1, C1: c, R2: r, C2: c}) != nil {
				return fmt.Errorf("--append: the rows are %d wide, and reach past the table in %s into %s, which is taken; nothing was written", len(cols), all, grid.FormatRef(s.Name, grid.Range{R1: r, C1: c, R2: r, C2: c}))
			}
		}
	}
	return nil
}
