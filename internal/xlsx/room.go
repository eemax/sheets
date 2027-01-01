package xlsx

import (
	"bytes"
	"fmt"

	"github.com/eemax/sheets/internal/grid"
)

// A sheet ends at row 1,048,576 and column XFD. Excel puts no line in that would push what a
// cell holds, a note, a table or a chart off its end, and neither does sheets; a rule's
// range or a reference that reaches past it is cut there or becomes #REF!, as there.

// roomFor refuses n lines before line at of a sheet, used as it is now, where they would push
// something off its end.
func roomFor(s *grid.Sheet, sheet string, used grid.Range, cols bool, at, n int) error {
	end, ends := grid.MaxRows, "row 1,048,576"
	line := func(r grid.Range) (int, int) { return r.R1, r.R2 }
	if cols {
		end, ends = grid.MaxCols, "column XFD"
		line = func(r grid.Range) (int, int) { return r.C1, r.C2 }
	}
	refuse := func(what string) error {
		unit := "row"
		if cols {
			unit = "column"
		}
		if n > 1 {
			unit = fmt.Sprintf("%d %ss", n, unit)
		} else {
			unit = "a " + unit
		}
		return &Refused{fmt.Errorf("%s has no room for %s more: %s would go past %s, its last. Nothing was changed, as in Excel; clear what stands there first", grid.QuoteSheet(sheet), unit, what, ends)}
	}
	off := func(r grid.Range) bool {
		_, last := line(r)
		return last >= at && last+n > end
	}
	if !used.Empty() && off(used) {
		at := grid.Range{R1: used.R2, C1: used.C1, R2: used.R2, C2: used.C2}
		if cols {
			at = grid.Range{R1: used.R1, C1: used.C2, R2: used.R2, C2: used.C2}
		}
		return refuse("what is in " + at.String())
	}
	if s == nil {
		return nil
	}
	for _, nt := range s.Notes {
		if r := (grid.Range{R1: nt.Row, C1: nt.Col, R2: nt.Row, C2: nt.Col}); off(r) {
			return refuse("the note on " + r.String())
		}
	}
	for _, m := range s.Merges {
		if off(m) {
			return refuse("the merged cells " + m.String())
		}
	}
	for _, t := range s.Tables {
		if off(t.Range) {
			return refuse("Excel table " + t.Name)
		}
	}
	for _, p := range s.Pivots {
		if off(p.Range) {
			return &Refused{fmt.Errorf("this would push pivot table %s off the end of %s; move the pivot table in Excel first", p.Name, grid.QuoteSheet(sheet))}
		}
	}
	for _, c := range s.Charts {
		// One that starts on the sheet is cut short at its end, as Excel draws it.
		if r, col, ok := grid.ParseCell(c.Anchor); ok && off(grid.Range{R1: r, C1: col, R2: r, C2: col}) {
			return refuse("the chart at " + c.Anchor)
		}
	}
	return nil
}

// onSheet refuses a cell there is none of.
func onSheet(sheet string, row, col int) error {
	if row >= 1 && col >= 1 && row <= grid.MaxRows && col <= grid.MaxCols {
		return nil
	}
	return &Refused{grid.Limitf("row %d, column %d of %s is past the end of the sheet, which has 1,048,576 rows and 16,384 columns (XFD): start earlier or split the input", row, col, grid.QuoteSheet(sheet))}
}

// readsBack holds a file about to be saved to what sheets reads: a save whose file cannot be
// read is none. A large file is not read whole again, which would take as long as the edit:
// the guard went over its rows and cells (sheetScan).
func readsBack(before, after []byte) error {
	const large = 2 << 20
	if len(after) > large || !bytes.HasPrefix(after, []byte("PK")) || sameBytes(before, after) {
		return nil
	}
	_, err := ReadBytes(after)
	if err == nil {
		return nil
	}
	if before != nil {
		if _, was := ReadBytes(before); was != nil {
			return nil // nor could it be before
		}
	}
	return fmt.Errorf("the file this would save cannot be read back: %w. Nothing was saved, and the file is as it was. This is a fault in sheets", err)
}
