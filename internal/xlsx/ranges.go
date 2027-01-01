package xlsx

import (
	"cmp"
	"fmt"
	"maps"
	"slices"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/eemax/sheets/internal/words"
	"github.com/xuri/excelize/v2"
)

// Range operations: clear, copy, move and sort. They work on a workbook
// as opened (each is a command of its own), reading cells from the parsed
// copy and styles, notes and links from excelize.

// taken is a cell's content taken up to be put down elsewhere.
type taken struct {
	cell    grid.Cell // its value; for a formula, its result
	formula string    // "" for a constant
	dynamic bool      // a dynamic array formula (it spills)
	// array: an array formula in one cell (entered with
	// Ctrl+Shift+Enter), which stays one where it goes.
	array   bool
	style   int
	note    *heldNote
	link    *grid.Link
	payload *cellPayload
}

func (h *taken) empty() bool {
	return h.cell.IsEmpty() && h.style == 0 && h.note == nil && h.link == nil && h.payload == nil
}

// block is what a range holds, by offset from its top-left cell.
type block struct {
	sheet  string
	r      grid.Range
	cells  *heldCells
	merges []grid.Range // merges inside r
}

// asSaved has a range operation, which reads the workbook as opened, begin
// from the changes made before it.
func (e *Editor) asSaved() error {
	if e.fresh() {
		return nil
	}
	return e.settleEdits()
}

// settleEdits makes the changes so far the workbook the editor works on, as if
// they were saved and it was opened again. What the session did, its report
// and what undo goes back to stay.
func (e *Editor) settleEdits() error {
	if e.thin != nil {
		return e.settleThin()
	}
	data, err := e.Render()
	if err != nil {
		return err
	}
	now, err := OpenEditorData(e.path, data)
	if err != nil {
		return err
	}
	now.values = e.values
	now.earlier = append(e.earlier, e.effects())
	now.warnings = e.warnings
	now.created = e.created
	now.opened = &openedFile{e.Before()}
	was := e.f
	*e = *now
	return was.Close()
}

// openedFile is the file a session began with (nil for a new one).
type openedFile struct{ data []byte }

func (e *Editor) fresh() bool { return e.changed.Len() == 0 && !e.structural && !e.sheetsChanged }

// stretch limits a range given as whole rows or columns to the part of the
// sheet in use, styled cells included.
func (e *Editor) stretch(sheet string, r grid.Range) grid.Range {
	if !r.OpenDown() && !r.OpenRight() {
		return r
	}
	return stretched(r, e.used(sheet), e.layouts[sheet], e.wb.Sheet(sheet))
}

// stretched is stretch, of a sheet in use over ext.
func stretched(r, ext grid.Range, lay *layout, s *grid.Sheet) grid.Range {
	if !r.OpenDown() && !r.OpenRight() {
		return r
	}
	if lay != nil {
		for _, c := range lay.styledCells() {
			ext = ext.Union(c)
		}
		if s != nil {
			for _, l := range s.Links {
				if l.Span.R1 != 0 {
					ext = ext.Union(l.Span)
					continue
				}
				ext = ext.Union(grid.Range{R1: l.Row, C1: l.Col, R2: l.Row, C2: l.Col})
			}
			for _, n := range s.Notes {
				ext = ext.Union(grid.Range{R1: n.Row, C1: n.Col, R2: n.Row, C2: n.Col})
			}
		}
	}
	if ext.Empty() {
		ext = grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}
	}
	if r.OpenDown() {
		r.R1, r.R2 = max(r.R1, 1), max(ext.R2, r.R1)
	}
	if r.OpenRight() {
		r.C1, r.C2 = max(r.C1, 1), max(ext.C2, r.C1)
	}
	return r
}

// spillsOn lists a sheet's dynamic arrays: anchor → the range it fills.
func (e *Editor) spillsOn(sheet string) map[[2]int]grid.Range {
	if lay := e.layouts[sheet]; lay != nil {
		return lay.spills
	}
	return nil
}

// setSpill notes the range a dynamic array fills.
func (l *layout) setSpill(anchor [2]int, r grid.Range) {
	l.spills[anchor] = r
	if l.wide == nil {
		return
	}
	if r.Rows()*r.Cols() > 1 {
		l.wide[anchor] = r
	} else {
		delete(l.wide, anchor)
	}
}

// wideSpills are the dynamic arrays that fill more than their own cell: each cell written
// asks about them, and a sheet may have a formula that gives one value in every row.
func (l *layout) wideSpills() map[[2]int]grid.Range {
	if l.wide == nil {
		l.wide = map[[2]int]grid.Range{}
		for a, r := range l.spills {
			if r.Rows()*r.Cols() > 1 {
				l.wide[a] = r
			}
		}
	}
	return l.wide
}

// ghosts gives what tells whether a cell shows part of a dynamic array's result: a
// value the file stores but that is not the cell's own.
func ghosts(spills map[[2]int]grid.Range) func(row, col int) bool {
	var wide []grid.Range
	starts := map[[2]int]bool{}
	for a, sp := range spills {
		if sp.Rows()*sp.Cols() > 1 {
			wide = append(wide, sp)
			starts[a] = true
		}
	}
	if len(wide) == 0 {
		return func(int, int) bool { return false }
	}
	var on grid.Areas
	for _, sp := range wide {
		on.Add(sp)
	}
	return func(row, col int) bool {
		if !starts[[2]int{row, col}] {
			return on.Meet(grid.Range{R1: row, C1: col, R2: row, C2: col})
		}
		// An array starts here: another may reach it all the same.
		return slices.ContainsFunc(wide, func(sp grid.Range) bool {
			return sp.Contains(row, col) && (sp.R1 != row || sp.C1 != col)
		})
	}
}

// checkTold refuses to take cells elsewhere that hold something sheets cannot read (a
// date that is none, a number of letters): they would come out empty there.
func checkTold(s *grid.Sheet, r grid.Range, spills map[[2]int]grid.Range, verb string) error {
	if verb == "copy" {
		for _, rg := range s.WhatIf {
			if !r.Intersect(rg).Empty() {
				return fmt.Errorf("cannot copy values from %s: recalculate and copy them in Excel", whatIfNamed(s.Name, rg))
			}
		}
	}
	var untold []string
	var ghost func(row, col int) bool
	s.Each(r, func(row, col int, c *grid.Cell) {
		if !c.Pending || c.Formula != "" {
			return
		}
		if _, ok := s.WhatIfAt(row, col); ok {
			return
		} // checkWhatIf handles a move
		if ghost == nil {
			ghost = ghosts(spills)
		}
		if !ghost(row, col) {
			untold = append(untold, grid.CellName(row, col))
		}
	})
	if len(untold) == 0 {
		return nil
	}
	return fmt.Errorf("cannot %s %s: the file holds something in %s that is no value (it reads as ?), and would be lost; write a value there first", verb, grid.FormatRef(s.Name, r), listOf(untold, 5))
}

// checkSpills refuses a range that holds part of a dynamic array's result
// without the formula, or the formula without all of its result.
func (e *Editor) checkSpills(sheet string, r grid.Range, verb string) error {
	for a, sp := range e.spillsOn(sheet) {
		if sp.Intersect(r).Empty() || sp.Rows()*sp.Cols() == 1 {
			continue
		}
		anchor := grid.CellName(a[0], a[1])
		if !r.Contains(a[0], a[1]) {
			return fmt.Errorf("%s holds part of the result of the dynamic array formula in %s (it fills %s); %s the formula's cell instead", grid.FormatRef(sheet, r), anchor, sp, verb)
		}
		if !within([]grid.Range{sp}, r) {
			return fmt.Errorf("%s holds the dynamic array formula in %s but not all of its result (%s); include all of it", grid.FormatRef(sheet, r), anchor, sp)
		}
	}
	return nil
}

// checkMerges refuses a range that cuts through merged cells. A paste of
// contents alone keeps the merges: check each value as Set does, before
// writing even the first cell (a script can catch a refusal).
func (e *Editor) checkMerges(sheet string, r grid.Range, contents *heldCells) ([]grid.Range, error) {
	ms, err := e.f.GetMergeCells(sheet, true)
	if err != nil {
		return nil, err
	}
	var inside []grid.Range
	for _, m := range ms {
		mr, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis())
		x := mr.Intersect(r)
		if err != nil || x.Empty() {
			continue
		}
		if contents != nil {
			// Only visit cells the block holds, even under a very large merge.
			for row := x.R1; row <= x.R2 && row-r.R1 < len(contents.rows); row++ {
				cells := contents.rows[row-r.R1]
				for col := x.C1; col <= x.C2 && col-r.C1 < len(cells); col++ {
					h := cells[col-r.C1]
					if h != nil && !h.cell.IsEmpty() && (row != mr.R1 || col != mr.C1) {
						return nil, hiddenByMerge(sheet, row, col, mr)
					}
				}
			}
			continue
		}
		if !within([]grid.Range{mr}, r) {
			return nil, fmt.Errorf("%s cuts through the merged cells %s; include all of them, or unmerge them first (sheets style <file> %s unmerge)", grid.FormatRef(sheet, r), mr, cliRange(sheet, mr))
		}
		inside = append(inside, mr)
	}
	return inside, nil
}

// cliRange writes a range for a suggested command, quoted for the shell.
func cliRange(sheet string, r grid.Range) string { return words.Quote(sheet + "!" + r.String()) }

// tableRows says which rows of r are a header or total row of an Excel
// table, which cannot be emptied or overwritten.
func (e *Editor) tableEdge(sheet string, r grid.Range) (tableNow, int, bool) {
	for _, t := range e.tablesOn(sheet) {
		if t.ref.Intersect(r).Empty() {
			continue
		}
		if t.headers > 0 && r.R1 <= t.ref.R1 && t.ref.R1 <= r.R2 {
			return t, t.ref.R1, true
		}
		if t.totals > 0 && r.R1 <= t.ref.R2 && t.ref.R2 <= r.R2 {
			return t, t.ref.R2, true
		}
	}
	return tableNow{}, 0, false
}

// take reads what a range holds: values and formulas (parts of a dynamic
// array's result are not the cells' own and are left out), styles, notes
// and links.
func (e *Editor) take(sheet string, r grid.Range) (*block, error) {
	return e.takeBlock(sheet, r, false)
}

// When the column defaults themselves go with a block (or are not
// pasted), take only cells that hold something of their own.
func (e *Editor) takeBlock(sheet string, r grid.Range, skipDefaults bool) (*block, error) {
	b := &block{sheet: sheet, r: r, cells: &heldCells{}}
	at := func(row, col int) *taken {
		return b.cells.make([2]int{row - r.R1, col - r.C1})
	}
	spills := e.spillsOn(sheet)
	if s := e.wb.Sheet(sheet); s != nil {
		ghost := ghosts(spills)
		s.Each(r, func(row, col int, c *grid.Cell) {
			if c.Formula == "" && ghost(row, col) {
				return
			}
			h := at(row, col)
			h.cell = e.wb.AsRead(s, row, col, c)
			h.formula = c.Formula
			if _, ok := spills[[2]int{row, col}]; ok && c.Formula != "" {
				h.dynamic = true
			}
			if rg, ok := e.legacyArrays()[keyOf(sheet, row, col)]; ok && c.Formula != "" && rg.Rows()*rg.Cols() == 1 {
				h.array = true
			}
		})
		for _, n := range s.Links {
			if r.Contains(n.Row, n.Col) {
				l := n
				at(n.Row, n.Col).link = &l
			}
		}
	}
	// Styles: of the cells with content, and of styled empty cells.
	var styled CellSet // by offset, from 1
	for k := range b.cells.all() {
		styled.Add(k[0]+1, k[1]+1)
	}
	if lay := e.layouts[sheet]; lay != nil {
		for _, run := range lay.cellsOver(r) {
			x := run.Intersect(r)
			for row := x.R1; row <= x.R2 && !x.Empty(); row++ {
				for col := x.C1; col <= x.C2; col++ {
					styled.Add(row-r.R1+1, col-r.C1+1)
				}
			}
		}
	}
	for col := r.C1; !skipDefaults && col <= r.C2; col++ { // and of those that show their column's
		id, err := e.f.GetColStyle(sheet, grid.ColName(col))
		if err != nil {
			return nil, err
		}
		last := r.R2
		if r.Rows() > 10000 {
			last = min(last, e.lastRow(sheet))
		}
		for row := r.R1; row <= last && id != 0; row++ {
			styled.Add(row-r.R1+1, col-r.C1+1)
		}
	}
	for i, j := range styled.All() {
		row, col := r.R1+i-1, r.C1+j-1
		id, err := e.f.styleAt(sheet, row, col)
		if err != nil {
			return nil, err
		}
		if id != 0 {
			at(row, col).style = id
		}
	}
	cs, err := e.comments(sheet)
	if err != nil {
		return nil, err
	}
	for _, c := range cs {
		row, col, ok := grid.ParseCell(c.Cell)
		if ok && r.Contains(row, col) {
			c := c
			at(row, col).note = &c
		}
	}
	if b.merges, err = e.checkMerges(sheet, r, nil); err != nil {
		return nil, err
	}
	for k, h := range b.cells.all() {
		h.payload, err = e.payloadAt(sheet, r.R1+k[0], r.C1+k[1])
		if err != nil {
			return nil, err
		}
		if h.empty() {
			b.cells.drop(k)
		}
	}
	return b, nil
}

// threadsIn tells whether a range holds a comment thread (Excel 365),
// which sheets cannot move or copy.
func (e *Editor) threadIn(sheet string, r grid.Range) (string, bool) {
	if s := e.wb.Sheet(sheet); s != nil {
		for _, n := range s.Notes {
			if n.Thread && r.Contains(n.Row, n.Col) {
				return grid.CellName(n.Row, n.Col), true
			}
		}
	}
	return "", false
}

// put writes a held cell. text is the formula to write (moved or
// shifted), when the cell holds one.
func (e *Editor) put(sheet string, row, col int, h *taken, text string, what pasteWhat) error {
	cell := grid.CellName(row, col)
	// Emptying a hidden cell would empty the merge's first cell instead.
	if what.contents && text == "" && h.cell.IsEmpty() {
		if _, hidden, err := e.mergedAt(sheet, row, col); err != nil {
			return err
		} else if hidden {
			what.contents = false
		}
	}
	if what.contents {
		e.noteFresh(sheet, row, col)
		e.typedAs.lose(keyOf(sheet, row, col))
		if err := e.clearSpill(sheet, row, col); err != nil {
			return err
		}
		delete(e.patches.errorCells[sheet], cell)
		if text != "" || h.cell.Kind != grid.Empty {
			if err := e.yieldSpill(sheet, row, col); err != nil {
				return err
			}
		}
		var err error
		switch {
		case text != "" && h.array:
			if err = e.f.SetCellFormula(sheet, cell, formula.ToFile(text), arrayOver(cell)...); err == nil {
				e.patches.markCell(sheet, cell, false)
				e.legacyArrays()[keyOf(sheet, row, col)] = grid.Range{R1: row, C1: col, R2: row, C2: col}
			}
		case text != "":
			delete(e.legacyArrays(), keyOf(sheet, row, col))
			// A formula keeps its kind where it goes, as Excel keeps it:
			// a plain one that reads a range where one value goes
			// (=B1:B2*100) stays plain, and does not spill.
			err = e.putBack(sheet, cell, text, h.dynamic)
		case h.payload != nil && (h.payload.hasText() || h.payload.storedError != ""):
			// Prepare the destination without interning the flattened text.
			err = e.f.SetCellDefault(sheet, cell, "")
		case h.cell.Kind == grid.Text:
			err = setText(e.f, sheet, cell, h.cell.Text)
		case h.cell.Kind == grid.Number:
			err = e.setNumber(sheet, cell, h.cell.Num)
		case h.cell.Kind == grid.Bool:
			err = e.f.SetCellBool(sheet, cell, h.cell.Bool)
		case h.cell.Kind == grid.Error:
			if err = e.f.SetCellDefault(sheet, cell, h.cell.Text); err == nil {
				if e.patches.errorCells[sheet] == nil {
					e.patches.errorCells[sheet] = map[string]bool{}
				}
				e.patches.errorCells[sheet][cell] = true
			}
		default:
			// No formula left behind either (excelize keeps an array
			// formula's, one marked to calculate always among them).
			if err = e.f.SetCellFormula(sheet, cell, ""); err == nil {
				err = e.f.SetCellDefault(sheet, cell, "")
			}
		}
		if err != nil {
			return fmt.Errorf("%s: %w", grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), err)
		}
		if h.payload != nil {
			if err := h.payload.place(e, sheet, row, col); err != nil {
				return err
			}
		}
		e.touch(sheet, row, col)
		if !h.cell.IsEmpty() {
			e.grow(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})
		}
		if f := e.wb.FormatOf(&h.cell); what.numFmt && h.cell.Kind == grid.Number && f.Kind != grid.General {
			// A cell with a number format of its own keeps it, as with
			// Excel's Paste Values.
			general, err := e.generalNumFmt(sheet, cell)
			if err != nil {
				return err
			}
			if general {
				code := f.Code
				if code == "" || strings.EqualFold(code, "General") {
					code = style.NumFmt(f, false)
				}
				if err := e.applyNumFmt(sheet, cell, code); err != nil {
					return err
				}
			}
		}
	}
	if what.formats {
		if err := e.setCellStyle(sheet, cell, cell, h.style); err != nil {
			return err
		}
		if h.style == 0 {
			if id, err := e.f.GetCellStyle(sheet, cell); err != nil {
				return err
			} else if id != 0 { // its column's
				if err := e.setCellStyle(sheet, cell, cell, e.xfsNow().plain()); err != nil {
					return err
				}
			}
		}
	}
	if what.borders {
		cur, err := e.f.GetCellStyle(sheet, cell)
		if err != nil {
			return err
		}
		if id := e.xfsNow().bordered(cur, h.style); id != cur {
			if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
				return err
			}
		}
	}
	if what.look {
		cur, err := e.f.GetCellStyle(sheet, cell)
		if err != nil {
			return err
		}
		if id := e.xfsNow().dressed(cur, h.style); id != cur {
			if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
				return err
			}
		}
	}
	if what.notes {
		if h.note != nil {
			if err := e.addHeldNote(sheet, cell, *h.note); err != nil {
				return err
			}
		} else if _, err := e.deleteNote(sheet, cell); err != nil {
			return err
		}
	}
	if what.links {
		if what.batch != nil {
			what.batch.put(sheet, row, col, h.link)
			return nil
		}
		return e.putLink(sheet, cell, h.link)
	}
	return nil
}

// setFormulaAs writes a formula, keeping it a dynamic array formula when
// it was one, though its text alone may not show it (=A1:A5).
func (e *Editor) setFormulaAs(sheet, cell, text string, dynamic bool) error {
	if !dynamic || dynamicFormula(formula.ToFile(text), sheet, e.definedAs) {
		return e.setFormula(sheet, cell, text, false)
	}
	if err := e.f.SetCellDefault(sheet, cell, ""); err != nil {
		return err
	}
	if err := e.f.SetCellFormula(sheet, cell, formula.ToFile(text), arrayOver(cell)...); err != nil {
		return err
	}
	e.patches.markCell(sheet, cell, true)
	return nil
}

// pasteWhat is what a paste writes. numFmt gives pasted values their
// number format when formats are not pasted (Excel's "values and number
// formats"): a date pasted as a value stays a date.
type pasteWhat struct {
	batch                                                         *linkBatch
	contents, formats, notes, links, numFmt, borders, look, rules bool
	columns                                                       bool // paste column defaults rather than repeating them down the sheet
}

var pasteAll = pasteWhat{contents: true, formats: true, notes: true, links: true}

// inOrder lists cells by row, then column: what is done cell by cell is
// done in the same order on every run, so the same edit saves the same file.
func inOrder[V any](cells map[[2]int]V) [][2]int {
	return slices.SortedFunc(maps.Keys(cells), func(a, b [2]int) int {
		return cmp.Or(cmp.Compare(a[0], b[0]), cmp.Compare(a[1], b[1]))
	})
}

// wipe empties the cells of r that a paste of what would otherwise leave
// behind: the cells a block does not cover. The result of a dynamic array
// in r goes before anything is pasted: gone with its formula, when a cell
// lands there (see clearSpill), it would take the cells pasted over it too.
func (e *Editor) wipe(sheet string, r grid.Range, keep *heldCells, what pasteWhat) error {
	if what.contents {
		for _, a := range inOrder(e.spillsOn(sheet)) {
			if r.Contains(a[0], a[1]) {
				if err := e.clearSpill(sheet, a[0], a[1]); err != nil {
					return err
				}
			}
		}
	}
	empty := &taken{}
	s := e.wb.Sheet(sheet)
	quick, err := e.blockPut(sheet, what)
	if err != nil {
		return err
	}
	clear := func(row, col int) error {
		if keep.at([2]int{row - r.R1, col - r.C1}) != nil {
			return nil
		}
		if what.columns {
			// A gap in the block shows the incoming column's default.
			// Pasting style zero over it would force an explicit plain look.
			id, err := e.f.GetColStyle(sheet, grid.ColName(col))
			if err != nil {
				return err
			}
			empty.style = id
		}
		if done, err := quick.put(row, col, empty, ""); done {
			return err
		}
		return e.put(sheet, row, col, empty, "", what)
	}
	var seen CellSet
	visit := func(row, col int) error {
		if !r.Contains(row, col) || !seen.put(row, col) {
			return nil
		}
		return clear(row, col)
	}
	if s != nil && what.contents {
		s.Each(r, func(row, col int, _ *grid.Cell) {
			if err == nil {
				err = visit(row, col)
			}
		})
	}
	if err != nil {
		return err
	}
	if lay := e.layouts[sheet]; lay != nil && (what.formats || what.look) {
		for _, run := range lay.cellsOver(r) {
			x := run.Intersect(r)
			for row := x.R1; row <= x.R2 && !x.Empty(); row++ {
				for col := x.C1; col <= x.C2; col++ {
					if err := visit(row, col); err != nil {
						return err
					}
				}
			}
		}
	}
	if !what.columns && (what.formats || what.look) { // and cells that show their column's look, as take does
		last := r.R2
		if r.Rows() > 10000 {
			last = min(last, e.lastRow(sheet))
		}
		for col := r.C1; col <= r.C2; col++ {
			id, err := e.f.GetColStyle(sheet, grid.ColName(col))
			if err != nil {
				return err
			}
			for row := r.R1; row <= last && id != 0; row++ {
				if err := visit(row, col); err != nil {
					return err
				}
			}
		}
	}
	if s != nil && what.notes {
		for _, n := range s.Notes {
			if !n.Thread {
				if err := visit(n.Row, n.Col); err != nil {
					return err
				}
			}
		}
	}
	if s != nil && what.links {
		for _, l := range s.Links {
			if err := visit(l.Row, l.Col); err != nil {
				return err
			}
		}
	}
	return nil
}

// ClearWhat is what clear takes away.
type ClearWhat struct {
	Contents bool // values and formulas
	Formats  bool // cell styles, merges, conditional formats within, recorded styling
	Notes    bool
	Links    bool
}

// RangeResult reports a range operation.
type RangeResult struct {
	From  string   `json:"from,omitempty"`
	To    string   `json:"to"`
	Cells int      `json:"cells"` // cells changed
	Notes []string `json:"notes,omitempty"`
}

// ClearRange empties cells: their contents, formats, notes or links, as
// asked. Data validation stays, as in Excel.
func (e *Editor) ClearRange(sheet string, r grid.Range, w ClearWhat) (RangeResult, error) {
	if err := e.asSaved(); err != nil {
		return RangeResult{}, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return RangeResult{}, err
	}
	columns := w.Formats && r.OpenDown()
	if !columns {
		r = e.stretch(sheet, r)
	}
	if err := e.checkPivot(sheet, r); err != nil {
		return RangeResult{}, err
	}
	res := RangeResult{To: grid.FormatRef(sheet, r)}
	if w.Contents {
		if t, row, ok := e.tableEdge(sheet, r); ok && row == t.ref.R1 {
			return res, fmt.Errorf("row %d is the header row of Excel table %s, which needs its column names; clear the rows below it", row, t)
		}
		if err := e.checkSpills(sheet, r, "clear"); err != nil {
			return res, err
		}
		if err := e.checkArrays(sheet, r, "clear", nil); err != nil {
			return res, err
		}
		defer e.dropArrays(sheet, r)
	}
	if w.Notes {
		if cell, ok := e.threadIn(sheet, r); ok {
			return res, fmt.Errorf("%s!%s holds a comment thread (Excel 365); sheets cannot remove those: delete it in Excel, or leave out --notes", grid.QuoteSheet(sheet), cell)
		}
	}
	if w.Links {
		if _, err := e.linkSpans(sheet, r, grid.Range{}); err != nil {
			return res, err
		}
	}
	var changed CellSet
	what := pasteWhat{contents: w.Contents, formats: w.Formats && !columns, notes: w.Notes, links: w.Links}
	if what.links {
		what.batch = e.collectLinks(sheet)
	}
	if w.Contents {
		if err := e.unshareSheet(sheet); err != nil {
			return res, err
		}
		if s := e.wb.Sheet(sheet); s != nil {
			ghost := ghosts(e.spillsOn(sheet))
			s.Each(r, func(row, col int, c *grid.Cell) {
				if c.Formula != "" || !ghost(row, col) {
					changed.Add(row, col)
				}
			})
		}
		// A dynamic array's result goes with its formula.
		for a := range e.spillsOn(sheet) {
			if r.Contains(a[0], a[1]) {
				if err := e.clearSpill(sheet, a[0], a[1]); err != nil {
					return res, err
				}
			}
		}
	}
	if what.formats {
		if lay := e.layouts[sheet]; lay != nil {
			for _, run := range lay.cellsOver(r) {
				x := run.Intersect(r)
				for row := x.R1; row <= x.R2 && !x.Empty(); row++ {
					for col := x.C1; col <= x.C2; col++ {
						changed.Add(row, col)
					}
				}
			}
		}
	}
	if s := e.wb.Sheet(sheet); s != nil {
		for _, n := range s.Notes {
			if w.Notes && r.Contains(n.Row, n.Col) {
				changed.Add(n.Row, n.Col)
			}
		}
		for _, l := range s.Links {
			if w.Links && r.Contains(l.Row, l.Col) {
				changed.Add(l.Row, l.Col)
			}
		}
	}
	if err := e.wipe(sheet, r, nil, what); err != nil {
		return res, err
	}
	if err := what.batch.apply(e); err != nil {
		return res, err
	}
	if columns {
		cleared := clearedLooks{cells: &changed}
		if _, err := e.styler().columns(sheet, r, nil, &cleared); err != nil {
			return res, err
		}
		for _, c := range cleared.cols {
			e.give(sheet, grid.Range{R1: 1, C1: c.From, R2: grid.MaxRows, C2: c.To})
		}
		for _, row := range cleared.rows {
			e.give(sheet, grid.Range{R1: row.From, C1: 1, R2: row.To, C2: grid.MaxCols})
		}
	}
	res.Cells = changed.Len()
	e.giveCells(sheet, &changed)
	if w.Formats {
		n, err := e.clearFormats(sheet, r)
		if err != nil {
			return res, err
		}
		if !columns {
			if err := e.setPlain(sheet, r); err != nil {
				return res, err
			}
		}
		res.Notes = append(res.Notes, n...)
		if w.Contents && w.Notes && w.Links {
			if err := e.changeObjects(sheet, objectEdit{src: r, clear: true}); err != nil {
				return res, err
			}
		}
	}
	return res, nil
}

// clearFormats takes away the formats of r beyond cell styles: merges,
// conditional formats lying within it, and recorded styling over it.
func (e *Editor) clearFormats(sheet string, r grid.Range) ([]string, error) {
	var notes []string
	if err := e.unmerge(sheet, r, false); err != nil {
		return nil, err
	}
	cfs, err := e.CondFormats(sheet)
	if err != nil {
		return nil, err
	}
	kept := 0
	for _, cf := range cfs {
		rs := sqrefRanges(cf.Range)
		if overlaps(rs, []grid.Range{r}) && !within(rs, r) {
			kept++
		}
	}
	if _, err := e.clearCondIn(sheet, []grid.Range{r}); err != nil {
		return nil, err
	}
	if kept > 0 {
		notes = append(notes, fmt.Sprintf("kept %s that reach beyond %s (sheets cond --list)", countOf(kept, "conditional format"), r))
	}
	if err := e.unrecordStyle(sheet, r, false); err != nil {
		return nil, err
	}
	return notes, nil
}

// unrecordStyle takes r out of the recorded styling of a sheet, so fmt does
// not lay it there again, and bands it again.
func (e *Editor) unrecordStyle(sheet string, r grid.Range, columns bool) error {
	for _, rec := range e.Records() {
		if rec.Kind != "style" && rec.Kind != unbanded || !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		var areas []grid.Range
		cut := false
		for _, a := range rec.Areas {
			at := styleArea(r, a, columns)
			if a.Intersect(at).Empty() {
				areas = append(areas, a)
				continue
			}
			cut = true
			areas = append(areas, subtract(a, at)...)
		}
		if cut {
			if err := e.setAreas(rec, areas); err != nil {
				return err
			}
		}
	}
	return nil
}

// dropValidation is ClearValidation for a range that may hold none.
func (e *Editor) dropValidation(sheet string, r grid.Range) error {
	_, err := e.ClearValidation(sheet, &r)
	return err
}

// validationsIn lists the data validation rules over r: each rule's part
// within r, with its formulas as they read from that part's first cell.
func (e *Editor) validationsIn(sheet string, r grid.Range) ([]*excelize.DataValidation, error) {
	if err := e.plainValidations(sheet); err != nil {
		return nil, err
	}
	dvs, err := e.validationsNow(sheet)
	if err != nil {
		return nil, err
	}
	var out []*excelize.DataValidation
	for _, dv := range dvs {
		rs := sqrefRanges(dv.Sqref)
		if len(rs) == 0 {
			continue
		}
		anchor := rs[0]
		var parts []string
		var first *grid.Range
		for _, x := range rs {
			if p := x.Intersect(r); !p.Empty() {
				parts = append(parts, p.String())
				if first == nil {
					first = &p
				}
			}
		}
		if first == nil {
			continue
		}
		c := *dv
		c.Sqref = strings.Join(parts, " ")
		// Formulas are relative to the first cell of the rule's range.
		dr, dc := first.R1-anchor.R1, first.C1-anchor.C1
		c.Formula1 = escapeXML(formula.Shift(unescapeXML(dv.Formula1), dr, dc))
		c.Formula2 = escapeXML(formula.Shift(unescapeXML(dv.Formula2), dr, dc))
		out = append(out, &c)
	}
	return out, nil
}

// moveValidationRefs has the validations of every sheet read cells cut and
// pasted where they went, as Excel does.
func (e *Editor) moveValidationRefs(m formula.Move) error {
	for _, sheet := range e.f.GetSheetList() {
		dvs, err := e.validationsNow(sheet)
		if err != nil {
			continue // a chart sheet
		}
		changed := false
		for _, dv := range dvs {
			for _, f := range []*string{&dv.Formula1, &dv.Formula2} {
				was := unescapeXML(*f)
				if now := movedIn(was, sheet, dv.Sqref, m); now != was {
					*f, changed = escapeXML(now), true
				}
			}
		}
		if !changed {
			continue
		}
		if err := e.f.beside().DeleteDataValidation(sheet); err != nil {
			return err
		}
		for _, dv := range dvs {
			if err := e.f.beside().AddDataValidation(sheet, dv); err != nil {
				return err
			}
		}
	}
	e.x14Rule(func(home string) func([]byte) []byte {
		return func(el []byte) []byte { return movedRule(el, home, m) }
	})
	return nil
}

// movedRule rewrites the formulas of a rule's element, a conditional format's
// or a validation's, for cells cut and pasted.
func movedRule(el []byte, home string, m formula.Move) []byte {
	sqref := ""
	withSqref(el, func(sq string) string { sqref = sq; return sq })
	return ruleFormulas(el, func(f string) string { return movedIn(f, home, sqref, m) })
}

// movedIn rewrites a rule's formula, written for the first of the cells it is
// on, for cells cut and pasted. When only some of the cells read what moved,
// one formula cannot say so, and it stays as it was.
func movedIn(f, home, sqref string, m formula.Move) string {
	now := formula.MoveRefs(f, home, home, m)
	rs := sqrefRanges(sqref)
	if now == f || len(rs) == 0 {
		return now
	}
	at := rs[0]
	for _, r := range rs {
		for _, c := range [][2]int{{r.R1, r.C1}, {r.R2, r.C2}} {
			dr, dc := c[0]-at.R1, c[1]-at.C1
			if there := formula.MoveRefs(formula.Shift(f, dr, dc), home, home, m); formula.Shift(there, -dr, -dc) != now {
				return f
			}
		}
	}
	return now
}

// placeValidations adds rules read by validationsIn at another place: each
// range and formula goes through fix.
func (e *Editor) placeValidations(sheet string, dvs []*excelize.DataValidation, dr, dc int, fix func(string) string) error {
	for _, dv := range dvs {
		var parts []string
		for _, x := range sqrefRanges(dv.Sqref) {
			y := grid.Range{R1: x.R1 + dr, C1: x.C1 + dc, R2: x.R2 + dr, C2: x.C2 + dc}
			if y.R1 < 1 || y.C1 < 1 || y.R2 > grid.MaxRows || y.C2 > grid.MaxCols {
				continue
			}
			parts = append(parts, y.String())
		}
		if len(parts) == 0 {
			continue
		}
		c := *dv
		c.Sqref = strings.Join(parts, " ")
		c.Formula1 = escapeXML(fix(unescapeXML(dv.Formula1)))
		c.Formula2 = escapeXML(fix(unescapeXML(dv.Formula2)))
		if err := e.f.beside().AddDataValidation(sheet, &c); err != nil {
			return err
		}
	}
	return nil
}

func escapeXML(s string) string {
	return strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;", `"`, "&quot;").Replace(s)
}

// recordsIn lists the recorded styling of a sheet over r: style entries
// with their areas cut to r, and cond entries of one range lying within it
// (a parted rule's go with the rule: carryConds).
func (e *Editor) recordsIn(sheet string, r grid.Range, columns bool) []Record {
	var out []Record
	for _, rec := range e.Records() {
		if !strings.EqualFold(rec.Sheet, sheet) {
			continue
		}
		switch rec.Kind {
		case "style", unbanded:
			var areas []grid.Range
			for _, a := range rec.Areas {
				if x := a.Intersect(styleArea(r, a, columns)); !x.Empty() {
					areas = append(areas, x)
				}
			}
			if len(areas) > 0 {
				rec.Areas = areas
				out = append(out, rec)
			}
		case "cond":
			if !rec.several() && within(rec.Areas, r) {
				out = append(out, rec)
			}
		}
	}
	return out
}

// placeRecords records styling taken from one place at another, moved by
// (dr, dc): style entries as they are, cond entries by applying their rule
// again there, its formula moved by fix.
func (e *Editor) placeRecords(sheet string, recs []Record, dr, dc int, fix func(string) string) error {
	for _, rec := range recs {
		var areas []grid.Range
		for _, a := range rec.Areas {
			areas = append(areas, grid.Range{R1: a.R1 + dr, C1: a.C1 + dc, R2: a.R2 + dr, C2: a.C2 + dc})
		}
		switch rec.Kind {
		case "style", unbanded:
			if err := e.addRecord(Record{Kind: rec.Kind, Sheet: sheet, Areas: areas, Args: rec.Args}); err != nil {
				return err
			}
		case "cond":
			args := append([]string{}, rec.Args...)
			for i, a := range args {
				if strings.HasPrefix(a, "=") {
					args[i] = "=" + fix(a[1:])
				}
			}
			if err := e.condOn(sheet, areas, args); err != nil {
				return err
			}
		}
	}
	return nil
}

// dest works out where a copy of src lands given at: its top-left cell, or
// a range the copy fills (a whole multiple of src, as Excel tiles a paste).
func dest(src, at grid.Range) ([]grid.Range, error) {
	if at.Rows() == 1 && at.Cols() == 1 || at.Rows() == src.Rows() && at.Cols() == src.Cols() {
		return []grid.Range{{R1: at.R1, C1: at.C1, R2: at.R1 + src.Rows() - 1, C2: at.C1 + src.Cols() - 1}}, nil
	}
	if at.Rows()%src.Rows() != 0 || at.Cols()%src.Cols() != 0 {
		return nil, fmt.Errorf("%s is %d×%d, which %s (%d×%d) does not fill evenly; give its top-left cell", at, at.Rows(), at.Cols(), src, src.Rows(), src.Cols())
	}
	var out []grid.Range
	for r := at.R1; r <= at.R2; r += src.Rows() {
		for c := at.C1; c <= at.C2; c += src.Cols() {
			out = append(out, grid.Range{R1: r, C1: c, R2: r + src.Rows() - 1, C2: c + src.Cols() - 1})
		}
	}
	return out, nil
}

// CopyOptions say what a copy takes.
type CopyOptions struct {
	Values   bool // values only: a formula gives its result; the target keeps its formats
	Formats  bool // formats only
	Borders  bool // borders only: the target keeps the rest of its look
	Formulas bool // values and formulas, without formats
	// Look is the look alone (font, fill, borders, and the number format where
	// the target has none of its own), no rules and no merges.
	Look bool
	// Rules are the conditional formats and validation alone: added, a cell
	// with a validation of its own keeps it.
	Rules bool
	// noNotes leaves the notes, as filling does.
	noNotes bool
}

// CopyRange copies cells as Excel's copy and paste does: values and
// formulas (relative references shift with them), formats, merges, notes,
// links, data validation, and the recorded styling over them. With
// Values, formulas paste their results.
func (e *Editor) CopyRange(from string, src grid.Range, to string, at grid.Range, o CopyOptions) (RangeResult, error) {
	if err := e.asSaved(); err != nil {
		return RangeResult{}, err
	}
	from, err := e.sheetName(from)
	if err != nil {
		return RangeResult{}, err
	}
	to, err = e.sheetName(to)
	if err != nil {
		return RangeResult{}, err
	}
	rows, cols := src.OpenRight(), src.OpenDown()
	columns := pasteColumns(src, at)
	given := src
	src = e.stretch(from, src)
	// Whole rows onto whole rows fill as many as they are given, over the
	// columns in use; whole columns the same.
	if rows && !cols && at.OpenRight() {
		at.C1, at.C2 = src.C1, src.C2
	}
	if cols && !rows && at.OpenDown() {
		at.R1, at.R2 = src.R1, src.R2
	}
	res := RangeResult{From: grid.FormatRef(from, src)}
	what := pasteAll
	switch {
	case o.Values:
		what = pasteWhat{contents: true, numFmt: true}
	case o.Formats:
		what = pasteWhat{formats: true}
	case o.Borders || o.Look || o.Rules:
		what = pasteWhat{borders: o.Borders, look: o.Look, rules: o.Rules}
	case o.Formulas:
		what = pasteWhat{contents: true}
	}
	if o.noNotes {
		what.notes = false
	} else {
		e.given = append(e.given, Given{Sheet: from, Range: src, Copied: true})
	}
	what.columns = what.formats && columns
	if what.links {
		what.batch = e.collectLinks(from, to)
	}
	if what.contents && !o.Values {
		if err := e.checkSpills(from, src, "copy"); err != nil {
			return res, err
		}
	}
	if what.contents && !o.Values {
		// Values alone read an array as it shows, part of it too.
		if err := e.checkArrays(from, src, "copy", func(rg grid.Range) error { return arrayNotCopied(from, rg, "copy") }); err != nil {
			return res, err
		}
	}
	if s := e.wb.Sheet(from); what.contents && s != nil {
		if err := checkTold(s, src, e.spillsOn(from), "copy"); err != nil {
			return res, err
		}
	}
	var spans []grid.Range
	if what.links {
		if spans, err = e.linkSpans(from, src, grid.Range{}); err != nil {
			return res, err
		}
	}
	if cell, ok := e.threadIn(from, src); ok && what.notes {
		return res, fmt.Errorf("%s holds a comment thread (Excel 365) in %s, which sheets cannot copy; copy around it, or copy --values", grid.FormatRef(from, src), cell)
	}
	b, err := e.takeBlock(from, src, columns && !what.borders && !what.look)
	if err != nil {
		return res, err
	}
	if o.Values {
		if err := e.valuesOf(b); err != nil {
			return res, err
		}
	}
	targets, err := dest(src, at)
	if err != nil {
		return res, err
	}
	var whole []tableNow // tables copied whole: each copy is one of its own
	if what.contents && what.formats {
		for _, t := range e.tablesOn(from) {
			if within([]grid.Range{t.ref}, src) {
				whole = append(whole, t)
			}
		}
	} else if what.contents && !o.Values {
		if err := e.checkTableFormulas(b); err != nil {
			return res, err
		}
	}
	for _, t := range whole {
		if oddTable.Match(t.xml) {
			return res, fmt.Errorf("Excel table %s is filled from a query or an XML map, which a copy would lose; copy --values", t)
		}
		for _, d := range targets {
			r := grid.Range{R1: d.R1 + t.ref.R1 - src.R1, C1: d.C1 + t.ref.C1 - src.C1, R2: d.R1 + t.ref.R2 - src.R1, C2: d.C1 + t.ref.C2 - src.C1}
			if err := e.checkTableCells(to, r, ""); err != nil {
				return res, fmt.Errorf("the copy of Excel table %s is a table too: %w", t, err)
			}
		}
	}
	var dvs []*excelize.DataValidation
	var recs []Record
	if what.formats || what.rules {
		e.apartConds(from)
		e.apartConds(to)
	}
	var conds *condSection // as they were before the copy
	were := e.condRecords(from)
	if what.formats || what.rules {
		if dvs, err = e.validationsIn(from, src); err != nil {
			return res, err
		}
		recs = e.recordsIn(from, src, what.columns)
		if what.rules {
			recs = slices.DeleteFunc(recs, func(r Record) bool { return r.Kind != "cond" })
		}
		if sec := e.patches.conds[from]; sec != nil {
			conds = sec.copy()
		}
	}
	if names, dynamic := e.namesAcross(b, to, what.contents && !o.Values, dvs, conds, whole); len(names) > 0 {
		res.Notes = append(res.Notes, fmt.Sprintf("copied formulas look up these names differently on %s than on %s: %s", grid.QuoteSheet(to), grid.QuoteSheet(from), listOf(names, 5)))
	} else if dynamic {
		res.Notes = append(res.Notes, fmt.Sprintf("INDIRECT in the copied formulas may resolve sheet-local names differently on %s", grid.QuoteSheet(to)))
	}
	if what.notes && len(targets) > 0 {
		if cell, ok := e.threadIn(to, targets[0].Union(targets[len(targets)-1])); ok {
			return res, fmt.Errorf("the copy would overwrite a comment thread (Excel 365) in %s!%s; copy elsewhere or use copy --values", grid.QuoteSheet(to), cell)
		}
	}
	if what.links && len(targets) > 0 {
		if _, err := e.linkSpans(to, targets[0].Union(targets[len(targets)-1]), grid.Range{}); err != nil {
			return res, err
		}
	}
	for _, d := range targets {
		if err := e.checkPivot(to, d); err != nil {
			return res, err
		}
		if d.R2 > grid.MaxRows || d.C2 > grid.MaxCols {
			return res, fmt.Errorf("copying %s to %s would run off the sheet", src, grid.CellName(d.R1, d.C1))
		}
		if what.contents {
			if t, row, ok := e.tableEdge(to, d); ok && row == t.ref.R1 {
				return res, fmt.Errorf("%s would overwrite row %d, the header row of Excel table %s, which names its columns; copy into its data rows", grid.FormatRef(to, d), row, t)
			}
			if err := e.checkSpills(to, d, "paste over"); err != nil {
				return res, err
			}
			if err := e.checkArrays(to, d, "paste over", nil); err != nil {
				return res, err
			}
		}
		var contents *heldCells
		if what.contents && !what.formats {
			contents = b.cells
		}
		if _, err := e.checkMerges(to, d, contents); err != nil {
			return res, err
		}
	}
	if err := e.unshareSheet(from); err != nil {
		return res, err
	}
	if err := e.unshareSheet(to); err != nil {
		return res, err
	}
	if what.formats {
		var own *grid.Range
		if strings.EqualFold(from, to) {
			own = &src
		}
		if err := e.pasteOver(to, targets, own); err != nil {
			return res, err
		}
	}
	tables := e.tablesOn(from)
	var noRow []string
	var copiedSpans []grid.Range
	if what.columns {
		if err := e.pasteColumnLooks(from, given, to, targets, false, &res); err != nil {
			return res, err
		}
	}
	for _, d := range targets {
		dr, dc := d.R1-src.R1, d.C1-src.C1
		for _, span := range spans {
			copiedSpans = append(copiedSpans, shifted(span, dr, dc))
		}
		names := map[string]string{}
		first := len(e.patches.tables)
		for _, t := range whole {
			names[t.name] = e.copyName(t.name)
			if err := e.copyTable(t, names[t.name], to, dr, dc, func(f string) string { return formula.Shift(f, dr, dc) }); err != nil {
				return res, err
			}
			res.Notes = append(res.Notes, fmt.Sprintf("Excel table %s was copied whole: the copy is table %s", t.name, names[t.name]))
		}
		// What was copied together names the copies, a table's own formulas too.
		renamed := func(f string) string {
			for _, t := range whole {
				f = formula.RenameTable(f, t.name, names[t.name])
			}
			return f
		}
		for i := first; i < len(e.patches.tables); i++ {
			t := &e.patches.tables[i]
			t.xml = tableFormula.ReplaceAllFunc(t.xml, func(b []byte) []byte { return rewriteGroup(tableFormula, b, renamed) })
		}
		if what.formats {
			if err := e.unmergeIn(to, d); err != nil {
				return res, err
			}
		}
		if what.contents {
			e.dropArrays(to, d)
		}
		if err := e.wipe(to, d, b.cells, what); err != nil {
			return res, err
		}
		quick, err := e.blockPut(to, what)
		if err != nil {
			return res, err
		}
		for k, h := range b.cells.all() {
			text := ""
			if h.formula != "" && !o.Values {
				text = tableNames(tables, formula.Shift(h.formula, dr, dc), from, src.R1+k[0], src.C1+k[1], to, d.R1+k[0], d.C1+k[1])
				text = renamed(text)
			}
			if done, err := quick.put(d.R1+k[0], d.C1+k[1], h, text); err != nil {
				return res, err
			} else if done {
				continue
			}
			if err := e.put(to, d.R1+k[0], d.C1+k[1], h, text, what); err != nil {
				return res, err
			}
		}
		res.Cells += b.cells.len()
		if what != (pasteWhat{contents: true}) && !o.Values {
			e.give(to, d)
		}
		if what.contents && !o.Values {
			noRow = append(noRow, e.noRowThere(to, d, b)...)
		}
		if what.formats {
			for _, m := range b.merges {
				if err := e.f.MergeCell(to, grid.CellName(m.R1+dr, m.C1+dc), grid.CellName(m.R2+dr, m.C2+dc)); err != nil {
					return res, err
				}
				e.dropMerges()
			}
			if err := e.unrecordStyle(to, d, what.columns); err != nil {
				return res, err
			}
		}
		if what.formats || what.rules {
			shift := func(f string) string { return formula.Shift(f, dr, dc) }
			if err := e.placeRecords(to, recs, dr, dc, shift); err != nil {
				return res, err
			}
		}
	}
	if err := what.batch.apply(e); err != nil {
		return res, err
	}
	if err := e.restoreLinkSpans(to, copiedSpans); err != nil {
		return res, err
	}
	if what.formats || what.rules {
		dr, dc := targets[0].R1-src.R1, targets[0].C1-src.C1
		c := condCarry{from: from, to: to, src: src, dst: targets, add: what.rules, recs: were, fix: func(f string) string { return formula.Shift(f, dr, dc) }}
		if err := e.copyValidations(to, dvs, src, targets, what); err != nil {
			return res, err
		}
		if err := e.carryPartConds(c); err != nil {
			return res, err
		}
		note, err := e.carryConds(conds, c)
		if err != nil {
			return res, err
		}
		if err := note(); err != nil {
			return res, err
		}
	}
	if what.contents && what.formats {
		notes, err := e.carryLines(from, given, to, targets, false)
		if err != nil {
			return res, err
		}
		res.Notes = append(res.Notes, notes...)
	}
	if len(noRow) > 0 {
		res.Notes = append(res.Notes, fmt.Sprintf("#VALUE! in %s, as in Excel: the formula asks for this row (@) of an Excel table that has no data in that row of sheet %s", listOf(noRow, 5), to))
	}
	all := targets[0]
	for _, d := range targets[1:] {
		all = all.Union(d)
	}
	res.To = grid.FormatRef(to, all)
	if what.contents && what.formats && !o.noNotes {
		if err := e.changeObjects(from, objectEdit{src: src, dst: targets, copy: true, across: !strings.EqualFold(from, to)}); err != nil {
			return res, err
		}
	}
	return res, nil
}

// unmergeIn undoes the merges inside r.
func (e *Editor) unmergeIn(sheet string, r grid.Range) error {
	return e.unmerge(sheet, r, true)
}

// UnmergeCell removes all intersecting merges, scanning and normalizing
// the sheet's entire list. Give it the whole rectangle once unless doing
// so would remove a merge crossing the boundary that must stay.
func (e *Editor) unmerge(sheet string, r grid.Range, inside bool) error {
	ms, err := e.f.GetMergeCells(sheet, true)
	if err != nil {
		return err
	}
	var gone []grid.Range
	partial := false
	for _, m := range ms {
		mr, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis())
		if err != nil || mr.Intersect(r).Empty() {
			continue
		}
		if !within([]grid.Range{mr}, r) {
			// excelize's overlap test can miss a cross with no corner
			// inside the other rectangle. Use exact ranges then too.
			partial = true
			if inside {
				continue
			}
		}
		gone = append(gone, mr)
	}
	if len(gone) == 0 {
		return nil
	}
	remove := gone
	if !partial {
		remove = []grid.Range{r}
	}
	for _, mr := range remove {
		if err := e.f.UnmergeCell(sheet, grid.CellName(mr.R1, mr.C1), grid.CellName(mr.R2, mr.C2)); err != nil {
			return err
		}
	}
	e.mergesChanged(sheet, gone...)
	return nil
}

// valuesOf turns a block's formulas into their results, as Paste Values
// does; a dynamic array's result is pasted whole.
func (e *Editor) valuesOf(b *block) error {
	s := e.wb.Sheet(b.sheet)
	if s == nil {
		return nil
	}
	// The results of dynamic arrays are values to paste too.
	for a, sp := range e.spillsOn(b.sheet) {
		if b.r.Intersect(sp).Empty() {
			continue
		}
		x := sp.Intersect(b.r)
		for row := x.R1; row <= x.R2; row++ {
			for col := x.C1; col <= x.C2; col++ {
				if row == a[0] && col == a[1] {
					continue
				}
				if c := s.At(row, col); c != nil && !c.IsEmpty() {
					k := [2]int{row - b.r.R1, col - b.r.C1}
					b.cells.make(k).cell = *c
				}
			}
		}
	}
	var unknown []string
	for k, h := range b.cells.all() {
		if h.formula == "" {
			continue
		}
		row, col := b.r.R1+k[0], b.r.C1+k[1]
		c := e.wb.Value(s, row, col)
		if c.Pending {
			v, _, ok := e.Evaluate(b.sheet, row, col)
			if !ok {
				unknown = append(unknown, grid.CellName(row, col))
				continue
			}
			c = &v
		}
		h.cell = grid.Cell{Kind: c.Kind, Num: c.Num, Text: c.Text, Bool: c.Bool, Fmt: c.Fmt}
		h.formula, h.dynamic, h.array, h.payload = "", false, false, nil
	}
	if len(unknown) > 0 {
		cells := unknown
		sort.Strings(unknown)
		more := ""
		if len(unknown) > 5 {
			more = fmt.Sprintf(" and %d more", len(unknown)-5)
			unknown = unknown[:5]
		}
		return &grid.UnknownCells{Sheet: b.sheet, Cells: cells, Err: fmt.Errorf("the sheets calculator cannot compute %s%s, so their values are unknown until Excel computes them; copy the formulas instead", strings.Join(unknown, ", "), more)}
	}
	return nil
}

// checkTableFormulas refuses to copy formulas that name an Excel table where
// what Excel would write is not the text they have: with the whole of a table
// goes a new table, under a name of Excel's choosing, which its formulas then
// name.
func (e *Editor) checkTableFormulas(b *block) error {
	tables := e.tablesOn(b.sheet)
	for k, h := range b.cells.all() {
		if h.formula == "" {
			continue
		}
		row, col := b.r.R1+k[0], b.r.C1+k[1]
		var own string // the table the cell is in
		for _, t := range tables {
			if t.ref.Contains(row, col) {
				own = t.name
			}
		}
		d := formula.DepsOf(h.formula)
		// A table's name alone (=ROWS(Sales)) is among the names.
		for _, name := range append(d.Tables, d.Names...) {
			if name == "" {
				if name = own; own == "" {
					return fmt.Errorf("%s holds =%s, whose table reference names no table and stands in none; name the table first, or copy --values", cliRange(b.sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}), formula.ShowAt(h.formula))
				}
			}
			for _, t := range tables {
				if strings.EqualFold(t.name, name) && within([]grid.Range{t.ref}, b.r) {
					return fmt.Errorf("%s holds the whole of Excel table %s, and its formulas name it (%s holds =%s): Excel makes the copy a table of its own, which formulas alone cannot be; copy it with its looks, the data rows without the header, or --values",
						cliRange(b.sheet, b.r), t, grid.CellName(row, col), formula.ShowAt(h.formula))
				}
			}
		}
	}
	return nil
}

// tableNames writes the table's name into the references of a copied formula
// that leave it out ([@Price]), as Excel does: they mean the table the cell
// is copied from (from, row, col) wherever they land. Within that table they
// stay as they are.
func tableNames(tables []tableNow, text, from string, row, col int, to string, toRow, toCol int) string {
	if !strings.Contains(text, "[") {
		return text
	}
	for _, t := range tables {
		if t.ref.Contains(row, col) && !(strings.EqualFold(from, to) && t.ref.Contains(toRow, toCol)) {
			return formula.QualifyTable(text, t.name)
		}
	}
	return text
}

// noRowThere lists the cells a copy to d gives a formula that asks for this
// row of a table (@) where the table has none: #VALUE!, as in Excel.
func (e *Editor) noRowThere(sheet string, d grid.Range, b *block) []string {
	var tables []formula.Table
	var out []string
	for k, h := range b.cells.all() {
		if !strings.Contains(h.formula, "[") {
			continue
		}
		if tables == nil {
			for _, t := range e.allTables() {
				tables = append(tables, t.formulaTable())
			}
		}
		cell := grid.CellName(d.R1+k[0], d.C1+k[1])
		f := e.formulaNow(sheet, d.R1+k[0], d.C1+k[1])
		if now, ok := formula.ExpandTables(f, sheet, d.R1+k[0], d.C1+k[1], tables, true); ok && strings.Count(now, "#VALUE!") > strings.Count(f, "#VALUE!") {
			out = append(out, cell)
		}
	}
	return out
}

// MoveRange moves cells as Excel's cut and paste does. Everything the
// cells hold goes with them: values, formulas (which keep reading the
// cells they read), formats, merges, notes, links, data validation and
// recorded styling. References anywhere in the workbook to the moved cells
// follow them; references to the cells pasted over become #REF!.
func (e *Editor) MoveRange(from string, src grid.Range, to string, at grid.Range) (RangeResult, error) {
	if err := e.asSaved(); err != nil {
		return RangeResult{}, err
	}
	from, err := e.sheetName(from)
	if err != nil {
		return RangeResult{}, err
	}
	to, err = e.sheetName(to)
	if err != nil {
		return RangeResult{}, err
	}
	given := src
	src = e.stretch(from, src)
	res := RangeResult{From: grid.FormatRef(from, src)}
	what := pasteAll
	what.columns = pasteColumns(given, at)
	what.batch = e.collectLinks(from, to)
	if what.columns && at.OpenDown() {
		at.R2 = src.R2
	}
	if !(at.Rows() == 1 && at.Cols() == 1 || at.Rows() == src.Rows() && at.Cols() == src.Cols()) {
		return res, fmt.Errorf("%s is %d×%d but %s is %d×%d; give the top-left cell to move to", at, at.Rows(), at.Cols(), src, src.Rows(), src.Cols())
	}
	m := formula.Move{From: from, Src: src, To: to, DR: at.R1 - src.R1, DC: at.C1 - src.C1}
	dst := m.Dst()
	res.To = grid.FormatRef(to, dst)
	same := strings.EqualFold(from, to)
	if m.DR == 0 && m.DC == 0 && same {
		return res, nil
	}
	if dst.R2 > grid.MaxRows || dst.C2 > grid.MaxCols {
		return res, fmt.Errorf("moving %s to %s would run off the sheet", src, grid.CellName(dst.R1, dst.C1))
	}
	spans, err := e.linkSpans(from, src, grid.Range{})
	if err != nil {
		return res, err
	}
	var leaving grid.Range
	if same {
		leaving = src
	}
	if _, err := e.linkSpans(to, dst, leaving); err != nil {
		return res, err
	}
	for _, x := range []struct {
		sheet string
		r     grid.Range
	}{{from, src}, {to, dst}} {
		for _, t := range e.tablesOn(x.sheet) {
			if !t.ref.Intersect(x.r).Empty() {
				return res, fmt.Errorf("%s reaches into Excel table %s; sheets does not move cells into, out of or within Excel tables (sort them with sheets sort)", grid.FormatRef(x.sheet, x.r), t)
			}
		}
	}
	if err := e.checkPivotCells(from, src, to, dst); err != nil {
		return res, err
	}
	if cell, ok := e.threadIn(from, src); ok {
		return res, fmt.Errorf("%s holds a comment thread (Excel 365) in %s, which sheets cannot move; move it in Excel", grid.FormatRef(from, src), cell)
	}
	if cell, ok := e.threadIn(to, dst); ok {
		return res, fmt.Errorf("the move would overwrite a comment thread (Excel 365) in %s!%s; move elsewhere or delete the thread in Excel", grid.QuoteSheet(to), cell)
	}
	if s := e.wb.Sheet(from); s != nil {
		if err := checkTold(s, src, e.spillsOn(from), "move"); err != nil {
			return res, err
		}
	}
	if err := e.checkSpills(from, src, "move"); err != nil {
		return res, err
	}
	if err := e.checkArrays(from, src, "move", func(rg grid.Range) error { return arrayNotCopied(from, rg, "move") }); err != nil {
		return res, err
	}
	if err := e.checkArrays(to, dst, "move onto", nil); err != nil {
		return res, err
	}
	for a, sp := range e.spillsOn(to) {
		if same && src.Contains(a[0], a[1]) || sp.Intersect(dst).Empty() || sp.Rows()*sp.Cols() == 1 {
			continue
		}
		if !dst.Contains(a[0], a[1]) || !within([]grid.Range{sp}, dst) {
			return res, fmt.Errorf("%s would land on part of the result of the dynamic array formula in %s (it fills %s); move it elsewhere", grid.FormatRef(to, dst), grid.CellName(a[0], a[1]), sp)
		}
	}
	b, err := e.takeBlock(from, src, what.columns)
	if err != nil {
		return res, err
	}
	dvs, err := e.validationsIn(from, src)
	if err != nil {
		return res, err
	}
	if names, dynamic := e.namesAcross(b, to, true, dvs, e.patches.conds[from], nil); len(names) > 0 {
		return res, fmt.Errorf("cannot move %s: formulas would look up these names differently on %s: %s; qualify the sheet's names or rename them with sheets name --rename first", res.From, grid.QuoteSheet(to), listOf(names, 5))
	} else if dynamic {
		return res, fmt.Errorf("cannot move %s: INDIRECT may resolve sheet-local names differently on %s. Use direct references or copy --values", res.From, grid.QuoteSheet(to))
	}
	// What it lands on, and the arrays in one cell it takes (they go with
	// their cells; see put).
	e.dropArrays(to, dst)
	e.dropArrays(from, src)
	e.give(from, src)
	e.give(to, dst)
	ms, err := e.f.GetMergeCells(to, true)
	if err != nil {
		return res, err
	}
	for _, mc := range ms {
		mr, err := grid.ParseRange(mc.GetStartAxis() + ":" + mc.GetEndAxis())
		if err != nil || mr.Intersect(dst).Empty() || within([]grid.Range{mr}, dst) || same && within([]grid.Range{mr}, src) {
			continue
		}
		return res, fmt.Errorf("%s would land on part of the merged cells %s; unmerge them first", grid.FormatRef(to, dst), mr)
	}
	if err := e.unshareSheet(from); err != nil {
		return res, err
	}
	if err := e.unshareSheet(to); err != nil {
		return res, err
	}

	var own *grid.Range
	if same {
		own = &src
	}
	if err := e.pasteOver(to, []grid.Range{dst}, own); err != nil {
		return res, err
	}
	e.went = append(e.went, Went{LineOp: LineOp{Sheet: from, Move: true, Src: src, To: to, DR: m.DR, DC: m.DC}})

	// What reads the cells: formulas, names, charts and conditional
	// formats follow them. Formulas reading a range the move took cells
	// out of keep reading the same range, as in Excel; say so.
	now, err := e.formulasNow()
	if err != nil {
		return res, err
	}
	var partial, broken []string
	rewritten := 0
	for _, f := range now {
		if strings.EqualFold(f.sheet, from) && src.Contains(f.row, f.col) {
			continue // moves with the block
		}
		if strings.EqualFold(f.sheet, to) && dst.Contains(f.row, f.col) {
			continue // pasted over
		}
		for _, u := range formula.RefUses(f.text) {
			sheet := u.Sheet
			if sheet == "" {
				sheet = f.sheet
			}
			if strings.EqualFold(sheet, from) && !u.Range.Intersect(src).Empty() && !within([]grid.Range{u.Range}, src) &&
				!(same && within([]grid.Range{dst}, u.Range)) {
				partial = append(partial, fmt.Sprintf("%s (=%s)", grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col}), formula.ShowAt(f.text)))
				break
			}
		}
		text := formula.MoveRefs(f.text, f.sheet, f.sheet, m)
		if text == f.text {
			continue
		}
		if err := e.rewriteFormula(f.sheet, f.row, f.col, text); err != nil {
			return res, err
		}
		e.touch(f.sheet, f.row, f.col)
		if strings.Count(text, "#REF!") > strings.Count(f.text, "#REF!") {
			broken = append(broken, grid.FormatRef(f.sheet, grid.Range{R1: f.row, C1: f.col, R2: f.row, C2: f.col}))
		} else {
			rewritten++
		}
	}
	putName := keepNames(e.f.beside())
	var lost []excelize.DefinedName // names of cells that were pasted over
	for _, n := range e.f.GetDefinedName() {
		if strings.HasPrefix(n.Name, "_xlnm.") || strings.HasPrefix(n.Name, recordPrefix) {
			continue
		}
		ref := formula.MoveRefs(strings.TrimPrefix(n.RefersTo, "="), "", "", m)
		if ref == strings.TrimPrefix(n.RefersTo, "=") {
			continue
		}
		if err := e.f.beside().DeleteDefinedName(&excelize.DefinedName{Name: n.Name, Scope: n.Scope}); err != nil {
			return res, err
		}
		if strings.Count(ref, "#REF!") > strings.Count(n.RefersTo, "#REF!") {
			lost = append(lost, n)
		}
		n.RefersTo = ref
		if err := putName(&n); err != nil {
			return res, err
		}
	}
	for _, n := range lost { // the formulas that read them do not say so themselves
		sheet := n.Scope
		if strings.EqualFold(sheet, "Workbook") {
			sheet = ""
		}
		if _, err := e.recomputeUsers(e.namesList(), n.Name, sheet); err != nil {
			return res, err
		}
	}
	e.apartConds(from)
	e.apartConds(to)
	var condsWere *condSection
	if sec := e.patches.conds[from]; sec != nil {
		condsWere = sec.copy()
	}
	moved := func(f string) string { return formula.MoveRefs(f, "", "", m) }
	e.patches.rangeRewrites = append(e.patches.rangeRewrites, moved)
	if err := e.changeObjects(from, objectEdit{src: src, dst: []grid.Range{dst}, across: !same}); err != nil {
		return res, err
	}
	e.follow(followStep{refs: moved, cells: moved, moved: true})
	for home, sec := range e.patches.conds {
		sec.each(func(el []byte) []byte { return movedRule(el, home, m) })
	}

	// Formats that belong to ranges: validation, recorded styling and
	// conditional formats.
	recs := e.recordsIn(from, src, what.columns)
	var conds []Record // cond entries, which follow on the same sheet
	var styles []Record
	for _, rec := range recs {
		if rec.Kind == "cond" {
			conds = append(conds, rec)
		} else {
			styles = append(styles, rec)
		}
	}
	carry := condCarry{from: from, to: to, src: src, dst: []grid.Range{dst}, cut: true, recs: e.condRecords(from), move: m, fix: func(f string) string { return formula.MoveRefs(f, from, to, m) }}
	noteParted, err := e.carryConds(condsWere, carry)
	if err != nil {
		return res, err
	}
	if sec := e.patches.conds[from]; sec != nil && same {
		// Those sheets cond recorded, wholly within the block, go with it.
		sec.each(func(el []byte) []byte {
			return withSqref(el, func(sq string) string {
				rs := sqrefRanges(sq)
				if len(rs) == 0 || !slices.ContainsFunc(conds, func(rec Record) bool { return sameCells(rec.Areas, rs) }) {
					return sq
				}
				var out []string
				for _, r := range rs {
					out = append(out, grid.Range{R1: r.R1 + m.DR, C1: r.C1 + m.DC, R2: r.R2 + m.DR, C2: r.C2 + m.DC}.String())
				}
				return strings.Join(out, " ")
			})
		})
	}
	// The cells: clear the dynamic arrays leaving, paste, then empty what
	// the block left.
	for a := range e.spillsOn(from) {
		if src.Contains(a[0], a[1]) {
			if err := e.clearSpill(from, a[0], a[1]); err != nil {
				return res, err
			}
		}
	}
	if err := e.unmergeIn(from, src); err != nil {
		return res, err
	}
	if err := e.unmergeIn(to, dst); err != nil {
		return res, err
	}
	if what.columns {
		if err := e.pasteColumnLooks(from, given, to, []grid.Range{dst}, true, &res); err != nil {
			return res, err
		}
	}
	if err := e.wipe(to, dst, b.cells, what); err != nil {
		return res, err
	}
	quick, err := e.blockPut(to, what)
	if err != nil {
		return res, err
	}
	for k, h := range b.cells.all() {
		text := ""
		if h.formula != "" {
			text = formula.MoveRefs(h.formula, from, to, m)
		}
		if done, err := quick.put(dst.R1+k[0], dst.C1+k[1], h, text); err != nil {
			return res, err
		} else if done {
			continue
		}
		if err := e.put(to, dst.R1+k[0], dst.C1+k[1], h, text, what); err != nil {
			return res, err
		}
		e.carry(keyOf(to, dst.R1+k[0], dst.C1+k[1]), h, text)
	}
	left := []grid.Range{src}
	if same {
		left = subtract(src, dst)
	}
	for _, r := range left {
		if err := e.wipe(from, r, nil, what); err != nil {
			return res, err
		}
	}
	for i, span := range spans {
		spans[i] = shifted(span, m.DR, m.DC)
	}
	if err := what.batch.apply(e); err != nil {
		return res, err
	}
	if err := e.restoreLinkSpans(to, spans); err != nil {
		return res, err
	}
	for _, mg := range b.merges {
		if err := e.f.MergeCell(to, grid.CellName(mg.R1+m.DR, mg.C1+m.DC), grid.CellName(mg.R2+m.DR, mg.C2+m.DC)); err != nil {
			return res, err
		}
		e.dropMerges()
	}
	res.Cells = b.cells.len()

	fix := func(f string) string { return formula.MoveRefs(f, from, to, m) }
	if err := e.dropValidation(from, src); err != nil {
		return res, err
	}
	if len(dvs) > 0 {
		if err := e.dropValidation(to, dst); err != nil {
			return res, err
		}
	}
	if err := e.moveValidationRefs(m); err != nil {
		return res, err
	}
	if len(dvs) > 0 {
		if err := e.placeValidations(to, dvs, m.DR, m.DC, fix); err != nil {
			return res, err
		}
	}
	if err := e.unrecordStyle(from, src, what.columns); err != nil {
		return res, err
	}
	if err := e.unrecordStyle(to, dst, what.columns); err != nil {
		return res, err
	}
	if err := e.placeRecords(to, styles, m.DR, m.DC, fix); err != nil {
		return res, err
	}
	movedAs := func(f string, rec Record) string { return movedIn(f, rec.Sheet, sqrefOfRanges(rec.Areas), m) } // as movedRule
	if same {
		for _, rec := range conds {
			areas := slices.Clone(rec.Areas)
			for i, r := range areas {
				areas[i] = grid.Range{R1: r.R1 + m.DR, C1: r.C1 + m.DC, R2: r.R2 + m.DR, C2: r.C2 + m.DC}
			}
			if err := e.setAreas(rec, areas); err != nil {
				return res, err
			}
		}
		if err := e.rewriteCondRecords(movedAs); err != nil {
			return res, err
		}
	} else {
		// Rules already recorded first: the ones re-made on the other
		// sheet take their formulas from fix.
		if err := e.rewriteCondRecords(movedAs); err != nil {
			return res, err
		}
		if err := e.placeRecords(to, conds, m.DR, m.DC, fix); err != nil {
			return res, err
		}
		for _, rec := range conds {
			if _, err := e.clearCondIn(from, rec.Areas); err != nil {
				return res, err
			}
		}
	}

	if err := e.carryPartConds(carry); err != nil {
		return res, err
	}
	if err := noteParted(); err != nil {
		return res, err
	}
	notes, err := e.carryLines(from, given, to, []grid.Range{dst}, true)
	if err != nil {
		return res, err
	}
	res.Notes = append(res.Notes, notes...)
	if rewritten > 0 {
		res.Notes = append(res.Notes, fmt.Sprintf("%s elsewhere now %s the cells where they went", countOf(rewritten, "formula"), map[bool]string{true: "reads", false: "read"}[rewritten == 1]))
	}
	if len(broken) > 0 {
		sort.Strings(broken)
		e.warnings = append(e.warnings, fmt.Sprintf("%s now %s #REF!: %s the cells the move pasted over, as in Excel: %s",
			countOf(len(broken), "formula"), map[bool]string{true: "contains", false: "contain"}[len(broken) == 1],
			map[bool]string{true: "it read", false: "they read"}[len(broken) == 1], listOf(broken, 10)))
	}
	if len(partial) > 0 {
		sort.Strings(partial)
		list := partial[:min(len(partial), 5)]
		if len(partial) > 5 {
			list = append(list, fmt.Sprintf("and %d more", len(partial)-5))
		}
		res.Notes = append(res.Notes, fmt.Sprintf("%s %s a range the move took cells out of, and still %s that range, as in Excel: %s",
			countOf(len(partial), "formula"), map[bool]string{true: "reads", false: "read"}[len(partial) == 1], map[bool]string{true: "reads", false: "read"}[len(partial) == 1], strings.Join(list, "; ")))
	}
	return res, nil
}

// arrayNotCopied refuses to copy or move a whole legacy array formula,
// which sheets would turn into a plain one.
func arrayNotCopied(sheet string, rg grid.Range, verb string) error {
	if rg.Rows()*rg.Cols() == 1 {
		return nil // an array formula in one cell goes as one (see put)
	}
	instead := "copy it with --values"
	if verb != "copy" {
		instead = "copy it with --values, then clear it"
	}
	return fmt.Errorf("%s holds the array formula %s (entered with Ctrl+Shift+Enter), which sheets cannot %s as an array yet: %s it in Excel, or %s",
		grid.FormatRef(sheet, rg), grid.FormatRef(sheet, rg), verb, verb, instead)
}
