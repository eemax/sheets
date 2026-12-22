package cli

import (
	"fmt"
	"strings"

	"github.com/dop251/goja"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
)

// Excel tables made and changed by scripts, and groups of rows and columns,
// as Office Scripts names them.

func (w *jsWorkbook) AddTable(address goja.Value, hasHeaders goja.Value) *jsTable {
	return w.GetActiveWorksheet().AddTable(address, hasHeaders)
}

// AddTable makes an Excel table of a range; without headers of its own, a
// header row goes in above it.
func (w *jsWorksheet) AddTable(address goja.Value, hasHeaders goja.Value) *jsTable {
	if !isGiven(address) {
		w.s.fail("addTable: give the range, and whether it has headers: addTable(\"A1:C9\", true)")
	}
	rg := w.s.rangeArg(address, w.GetRange("A1"))
	area, name := rg.bounded(), w.s.sheetName(rg.sheet)
	ch, err := w.s.rangeEditor().AddTable(name, area, book.TableOptions{NoHeader: isGiven(hasHeaders) && !hasHeaders.ToBoolean()})
	w.s.changedTable(ch, "made "+ch.Range+" Excel table "+ch.Table, err)
	return &jsTable{s: w.s, name: ch.Table, excel: true}
}

// changedTable reports a change of a table, or fails the script.
func (s *scriptSession) changedTable(ch book.TableChange, done string, err error) {
	s.must(err)
	s.done = append(s.done, done)
	s.warnings = append(s.warnings, ch.Notes...)
	if len(ch.Unmerged) > 0 {
		s.warnings = append(s.warnings, unmergedText(ch.Unmerged))
	}
	for _, m := range ch.Moved {
		moved, beside := movedText(m, s.file)
		s.done = append(s.done, moved)
		if beside != "" {
			s.warnings = append(s.warnings, beside)
		}
	}
}

// own fails for a table of a sheet that is no Excel table.
func (t *jsTable) own(what string) {
	if !t.excel {
		t.s.fail("%s: %s is a plain range, not an Excel table; worksheet.addTable makes one", what, t.name)
	}
}

func (t *jsTable) SetName(name string) {
	t.own("setName")
	ch, err := t.s.rangeEditor().RenameTable(t.name, name)
	t.s.changedTable(ch, "renamed Excel table "+t.name+" to "+ch.Table, err)
	t.name = ch.Table
}

func (t *jsTable) Resize(to goja.Value) {
	t.own("resize")
	if !isGiven(to) {
		t.s.fail("resize: give the table's new range")
	}
	rg := t.s.rangeArg(to, t.GetRange())
	if on := t.sheet().Name; !strings.EqualFold(t.s.sheetName(rg.sheet), on) {
		t.s.fail("resize: %s is on another sheet than %s, which stays on %s", rg.GetAddress(), t.name, on)
	}
	ch, err := t.s.rangeEditor().ResizeTable(t.name, rg.bounded())
	t.s.changedTable(ch, fmt.Sprintf("Excel table %s is now %s", ch.Table, ch.Range), err)
}

// ConvertToRange turns the table back into a range, and gives that.
func (t *jsTable) ConvertToRange() *jsRange {
	t.own("convertToRange")
	rg := t.GetRange()
	ch, err := t.s.rangeEditor().RemoveTable(t.name)
	t.s.changedTable(ch, "Excel table "+t.name+" is a range again", err)
	return rg
}

func (t *jsTable) Delete() {
	t.s.fail("delete: sheets does not take a table's cells away with it; convertToRange() keeps them, and clear() on the range empties them")
}

func (t *jsTable) SetPredefinedTableStyle(style string) {
	t.own("setPredefinedTableStyle")
	if style == "" {
		style = "none"
	}
	ch, err := t.s.rangeEditor().SetTableStyle(t.name, style)
	t.s.changedTable(ch, "restyled Excel table "+t.name, err)
}

func (t *jsTable) GetPredefinedTableStyle() string {
	t.own("getPredefinedTableStyle")
	if nt := t.sheet().TableAt(t.part("#All").r); nt != nil {
		return nt.Style
	}
	return ""
}

func (t *jsTable) SetShowTotals(on bool) {
	t.own("setShowTotals")
	if on == t.GetShowTotals() {
		return
	}
	ch, err := t.s.rangeEditor().SetTotals(t.name, on, nil)
	done := "a total row put on Excel table " + t.name
	if !on {
		done = "the total row taken off Excel table " + t.name
	}
	t.s.changedTable(ch, done, err)
}

func (t *jsTable) SetShowHeaders(on bool) {
	if !on {
		t.s.fail("setShowHeaders: sheets keeps a table's header row")
	}
}

// grouping reads a group option: rows, or columns.
func (r *jsRange) grouping(by goja.Value, what string) (sheet string, cols bool, from, to int) {
	rows, whole := r.lines()
	word := ""
	if isGiven(by) {
		word = strings.ToLower(by.String())
	} else if rows != whole {
		word = map[bool]string{true: "byrows", false: "bycolumns"}[rows]
	}
	sheet = r.s.sheetName(r.sheet)
	switch word {
	case "byrows":
		return sheet, false, r.r.R1, r.r.R2
	case "bycolumns":
		return sheet, true, r.r.C1, r.r.C2
	}
	r.s.fail("%s: say what to group by, ExcelScript.GroupOption.byRows or byColumns", what)
	return
}

func (r *jsRange) grouped(what, did string, by goja.Value, fn func(ed book.Editor, sheet string, cols bool, from, to int) (book.GroupResult, error)) {
	sheet, cols, from, to := r.grouping(by, what)
	g, err := fn(r.s.rangeEditor(), sheet, cols, from, to)
	r.s.must(err)
	word := "row"
	if cols {
		word = "column"
	}
	done := did + " " + word + "s " + grid.LineText(cols, from, to)
	if at := strings.Join(g.Groups, ", "); at != "" && at != g.Lines {
		done = did + " " + word + "s " + at + ", the whole group at " + g.Lines
		if len(g.Groups) > 1 {
			done = did + " " + word + "s " + at + ", the groups at " + g.Lines
		}
	}
	r.s.done = append(r.s.done, done)
	if g.Hidden != "" {
		r.s.warnings = append(r.s.warnings, "still hidden, as in Excel: "+g.Hidden)
	}
	r.s.warnings = append(r.s.warnings, g.Notes...)
}

func (r *jsRange) Group(by goja.Value) {
	r.grouped("group", "grouped", by, func(ed book.Editor, sheet string, cols bool, from, to int) (book.GroupResult, error) {
		return ed.Group(sheet, cols, from, to, nil)
	})
}

func (r *jsRange) Ungroup(by goja.Value) {
	r.grouped("ungroup", "ungrouped", by, func(ed book.Editor, sheet string, cols bool, from, to int) (book.GroupResult, error) {
		return ed.Ungroup(sheet, cols, from, to)
	})
}

func (r *jsRange) HideGroupDetails(by goja.Value) {
	r.grouped("hideGroupDetails", "folded", by, func(ed book.Editor, sheet string, cols bool, from, to int) (book.GroupResult, error) {
		return ed.Fold(sheet, cols, from, to, true)
	})
}

func (r *jsRange) ShowGroupDetails(by goja.Value) {
	r.grouped("showGroupDetails", "unfolded", by, func(ed book.Editor, sheet string, cols bool, from, to int) (book.GroupResult, error) {
		return ed.Fold(sheet, cols, from, to, false)
	})
}

func (w *jsWorksheet) ShowOutlineLevels(rows, cols int) {
	w.s.fail("showOutlineLevels: fold and open groups by the rows or columns in them: range.hideGroupDetails(ExcelScript.GroupOption.byRows), showGroupDetails")
}
