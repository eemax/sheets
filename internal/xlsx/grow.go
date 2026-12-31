package xlsx

import (
	"fmt"
	"regexp"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// What an Excel table does by itself as it gets rows: its calculated
// columns are filled in, and it takes in a row typed right below it (Excel's
// "Include new rows and columns in table"). Both editors decide it here.

// A tableHost is an editor as those rules see it.
type tableHost interface {
	tablesOf(sheet string) []tableNow
	checkPivot(sheet string, r grid.Range) error
	// formulaNow is a cell's formula as it stands, contentNow whether the
	// cell holds anything.
	formulaNow(sheet string, row, col int) string
	contentNow(sheet string, row, col int) bool
	// typedNow is what the session wrote to a cell that was empty.
	typedNow(sheet string, row, col int) (input.Value, bool)
	Set(sheet string, row, col int, v input.Value) error
	// SetLike writes a formula filled down from row from: entered with
	// Ctrl+Shift+Enter where that one is.
	SetLike(sheet string, row, col, from int, v input.Value) error
	note(what string)
	// typedIn are the cells of a sheet typedNow has.
	typedIn(sheet string) [][2]int
}

// fillCalculated writes the formulas of a table's calculated columns into
// its rows at..at+n-1, where they hold nothing, as Excel does.
func fillCalculated(h tableHost, sheet string, at, n int) error {
	for _, t := range h.tablesOf(sheet) {
		first, last := t.ref.R1+t.headers, t.ref.R2-t.totals
		if at < first || at+n-1 > last {
			continue
		}
		var filled []string
		for i, calc := range t.calculated() {
			col := t.ref.C1 + i
			if calc == "" || col > t.ref.C2 {
				continue
			}
			// As the nearest row holding it has it: a row may override it.
			key, _ := formula.Pattern(calc, first, col)
			text, from := calc, first
			like := 0 // a row whose formula says how the column's are stored
			look := func(r int) bool {
				f := h.formulaNow(sheet, r, col)
				if f == "" {
					return false
				}
				if like == 0 {
					like = r
				}
				k, _ := formula.Pattern(f, r, col)
				if k == key {
					text, from, like = f, r, r
				}
				return k == key
			}
			for d := 1; d <= 1000; d++ {
				if at-d >= first && look(at-d) || at+n-1+d <= last && look(at+n-1+d) {
					break
				}
			}
			if like == 0 {
				like = from
			}
			wrote := false
			for r := at; r < at+n; r++ {
				if h.contentNow(sheet, r, col) {
					continue
				}
				if err := h.SetLike(sheet, r, col, like, input.Value{Formula: formula.Shift(text, r-from, 0)}); err != nil {
					return err
				}
				wrote = true
			}
			if wrote {
				_, shown := formula.Pattern(text, from, col)
				filled = append(filled, grid.ColName(col)+" ="+formula.AsTyped(shown, t.name))
			}
		}
		if len(filled) > 0 {
			h.note(fmt.Sprintf("filled the calculated %s of Excel table %s in the new %s, as Excel does: %s",
				plural(len(filled), "column"), t.name, plural(n, "row"), strings.Join(filled, ", ")))
		}
	}
	return nil
}

func plural(n int, word string) string {
	if n == 1 {
		return word
	}
	return word + "s"
}

// typedBelow is how many rows typed right below a table it takes in: rows
// that were empty across its columns and now hold a value. A formula alone
// does not make a row of it, as in Excel; nor, unlike Excel, does a total
// (a formula over one of its columns), which nobody means as a row of data.
func typedBelow(h tableHost, sheet string, t tableNow) int {
	if t.totals > 0 {
		return 0
	}
	n := 0
	last, _ := roomBeside(h, sheet, t)
	for row := t.ref.R2 + 1; row <= last; row++ {
		value := false
		for col := t.ref.C1; col <= t.ref.C2; col++ {
			v, ok := h.typedNow(sheet, row, col)
			switch {
			case !ok:
				if h.contentNow(sheet, row, col) {
					return n
				}
			case v.Formula != "":
				if totals(v.Formula, sheet, t, row) {
					return n
				}
			case !v.IsEmpty():
				value = true
			}
		}
		if !value {
			return n
		}
		n++
	}
	return n
}

// roomBeside is how far below a table (right of it) no other one is, which may
// just have been made there: a cell is in one table at most.
func roomBeside(h tableHost, sheet string, t tableNow) (row, col int) {
	row, col = grid.MaxRows, grid.MaxCols
	for _, o := range h.tablesOf(sheet) {
		if o.ref.R1 > t.ref.R2 && o.ref.C1 <= t.ref.C2 && o.ref.C2 >= t.ref.C1 {
			row = min(row, o.ref.R1-1)
		}
		if o.ref.C1 > t.ref.C2 && o.ref.R1 <= t.ref.R2 && o.ref.R2 >= t.ref.R1 {
			col = min(col, o.ref.C1-1)
		}
	}
	return row, col
}

// typedBeside is how many columns right of a table it takes in: headers
// typed next to its own, over cells that hold nothing the file had.
func typedBeside(h tableHost, sheet string, t tableNow) int {
	if t.headers == 0 {
		return 0
	}
	n := 0
	_, last := roomBeside(h, sheet, t)
	for col := t.ref.C2 + 1; col <= last; col++ {
		v, ok := h.typedNow(sheet, t.ref.R1, col)
		if !ok || v.Kind != grid.Text || v.Formula != "" || strings.TrimSpace(v.Text) == "" {
			return n
		}
		for row := t.ref.R1 + 1; row <= t.ref.R2; row++ {
			if _, mine := h.typedNow(sheet, row, col); !mine && h.contentNow(sheet, row, col) {
				return n
			}
		}
		n++
	}
	return n
}

// totals tells whether a formula in a row below a table reads one of its
// columns whole.
func totals(f, sheet string, t tableNow, row int) bool {
	first := t.ref.R1 + t.headers
	for _, u := range formula.RefUses(f) {
		if (u.Sheet == "" || strings.EqualFold(u.Sheet, sheet)) && u.Range.R1 <= first && u.Range.R2 >= t.ref.R2 && u.Range.R2 < row &&
			u.Range.C1 >= t.ref.C1 && u.Range.C2 <= t.ref.C2 {
			return true
		}
	}
	at := regexp.MustCompile(`(?i)(?:^|[^\\` + formula.NameChars + `])` + regexp.QuoteMeta(t.name) + `(\[[^@#]|[^(\[` + formula.NameChars + `]|$)`)
	return at.MatchString(f)
}

// growTables lets a sheet's Excel tables take in the rows typed below them.
func growTables(h tableHost, sheet string, extend func(body grid.Range, n int) error) error {
	for _, t := range h.tablesOf(sheet) {
		n := typedBelow(h, sheet, t)
		if n == 0 {
			continue
		}
		body := t.ref
		body.R1 += t.headers
		if err := h.checkPivot(sheet, grid.Range{R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2}); err != nil {
			return err
		}
		if err := extend(body, n); err != nil {
			return err
		}
		t.ref.R2 += n
		h.note(fmt.Sprintf("Excel table %s took in the %s below it, as in Excel: it is now %s", t.name, map[bool]string{true: "row", false: countOf(n, "row")}[n == 1], t.ref))
		if err := fillCalculated(h, sheet, t.ref.R2-n+1, n); err != nil {
			return err
		}
	}
	return nil
}

// The full editor as a tableHost.

func (e *Editor) tablesOf(sheet string) []tableNow { return e.tablesOn(sheet) }

// SetLike is Set for a formula filled down from row from: an array formula
// (entered with Ctrl+Shift+Enter) where that one is, and a plain one where that
// one is plain.
func (e *Editor) SetLike(sheet string, row, col, from int, v input.Value) error {
	rg, legacy := e.legacyArrays()[keyOf(sheet, from, col)]
	v.Plain = !legacy && e.formulaNow(sheet, from, col) != "" && !e.wasDynamic(sheet, grid.CellName(from, col))
	if err := e.Set(sheet, row, col, v); err != nil || !legacy || rg.Rows()*rg.Cols() != 1 {
		return err
	}
	e.patches.markCell(sheet, grid.CellName(row, col), false)
	return e.SetArray(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col}, v.Formula)
}

func (e *Editor) note(what string) { e.did = append(e.did, what) }

func (e *Editor) formulaNow(sheet string, row, col int) string {
	if t := e.f.on(sheet); t != nil && !t.formulaAt(e.f, row, col) {
		return ""
	}
	f, err := e.f.GetCellFormula(sheet, grid.CellName(row, col))
	if err != nil {
		return ""
	}
	return formula.FromFile(f)
}

func (e *Editor) contentNow(sheet string, row, col int) bool {
	if e.formulaNow(sheet, row, col) != "" {
		return true
	}
	v, err := e.f.GetCellValue(sheet, grid.CellName(row, col), excelize.Options{RawCellValue: true})
	return err == nil && v != ""
}

func (e *Editor) typedNow(sheet string, row, col int) (input.Value, bool) {
	if tc := e.typed[keyOf(sheet, row, col)]; tc != nil {
		return tc.v, true
	}
	return input.Value{}, false
}

// growAll lets every Excel table the session typed next to take that in.
func (e *Editor) growAll() error {
	e.unfilled = nil
	near := map[string]bool{}
	for k := range e.typed {
		near[k.sheet] = true
	}
	for _, sheet := range e.f.GetSheetList() {
		nextTo := near[strings.ToLower(sheet)]
		if nextTo {
			if err := e.growBeside(sheet); err != nil {
				return err
			}
		}
		if err := e.rememberColumns(sheet); err != nil {
			return err
		}
		if !nextTo {
			continue
		}
		err := growTables(e, sheet, func(body grid.Range, n int) error { return e.takeRows(sheet, body, n) })
		if err != nil {
			return err
		}
		e.unfilled = append(e.unfilled, notFilled(e, sheet)...)
		e.tookSpills(sheet)
	}
	return nil
}

// takeRows makes n rows typed below a table's body rows of it: they take
// its look, under the formats of the values typed.
func (e *Editor) takeRows(sheet string, body grid.Range, n int) error {
	r := grid.Range{R1: body.R2 + 1, C1: body.C1, R2: body.R2 + n, C2: body.C2}
	kept := map[string]int{} // cells styled since they were typed
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			id, err := e.styleAt(sheet, row, col)
			if err != nil {
				return err
			}
			if tc := e.typed[keyOf(sheet, row, col)]; tc != nil && id != tc.style {
				kept[grid.CellName(row, col)] = id
			}
		}
	}
	had := map[int]int{} // what the last row's cells took as they were typed
	for col := r.C1; col <= r.C2; col++ {
		if tc := e.typed[keyOf(sheet, r.R2, col)]; tc != nil {
			had[col] = max(tc.took, 0)
		}
	}
	e.ExtendTable(sheet, body, n)
	if err := e.handDown(sheet, r, had); err != nil {
		return err
	}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			tc := e.typed[keyOf(sheet, row, col)]
			if tc == nil {
				continue
			}
			cell := grid.CellName(row, col)
			id, ok := kept[cell]
			if !ok {
				cur, err := e.styleAt(sheet, row, col)
				if err != nil {
					return err
				}
				id = cur
				for _, f := range tc.fmts {
					if id, err = e.xfsNow().typed(id, f, e.withNumFmt); err != nil {
						return err
					}
				}
			}
			tc.style = id
			if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
				return err
			}
		}
	}
	return nil
}

// handDown gives the cells typed below rows r, which a table just took in,
// the look those rows took there, where they had theirs (had) from them.
func (e *Editor) handDown(sheet string, r grid.Range, were map[int]int) error {
	for col := r.C1; col <= r.C2; col++ {
		from := e.typed[keyOf(sheet, r.R2, col)]
		if from == nil {
			continue
		}
		look, had, above := max(from.took, 0), were[col], from.v.Formula != ""
		for row := r.R2 + 1; look != had; row++ {
			tc := e.typed[keyOf(sheet, row, col)]
			if tc == nil || tc.was != 0 {
				break
			}
			// As inherited has it: a formula under a value takes less.
			f := tc.v.Formula != ""
			had, look = e.xfsNow().under(had, f, above), e.xfsNow().under(look, f, above)
			if max(tc.took, 0) != had {
				break
			}
			above, tc.took = f, look
			if id, err := e.styleAt(sheet, row, col); err != nil || id != tc.style {
				if err != nil {
					return err
				}
				continue // styled since
			}
			id := look
			for _, f := range tc.fmts {
				var err error
				if id, err = e.xfsNow().typed(id, f, e.withNumFmt); err != nil {
					return err
				}
			}
			tc.style = id
			cell := grid.CellName(row, col)
			if err := e.setCellStyle(sheet, cell, cell, id); err != nil {
				return err
			}
		}
	}
	return nil
}

// qualifyWritten names the table in the references of formulas written in an
// Excel table that leave it out ([@Price]): the file has to.
func (e *Editor) qualifyWritten() error {
	for _, sheet := range e.f.GetSheetList() {
		ts := e.tablesOn(sheet)
		k := strings.ToLower(sheet)
		written := []*CellSet{e.changed.On(k), e.handed.On(k)}
		if len(ts) == 0 {
			written = []*CellSet{e.entries.On(k)}
		}
		for _, cells := range written {
			if cells == nil {
				continue
			}
			for row, col := range cells.All() {
				t := tableHere(ts, row, col)
				entered := e.entries.Has(k, row, col)
				if t == nil && !entered {
					continue
				}
				f := e.formulaNow(sheet, row, col)
				now, err := t.writtenFormula(sheet, row, col, f, entered)
				if err != nil {
					return err
				}
				if now != f {
					if err := e.rewriteFormula(sheet, row, col, now); err != nil {
						return err
					}
				}
			}
		}
	}
	return nil
}

// asColumn tells whether a formula of a cell is its calculated column's as
// the file has it: without the table's name in XlsxWriter's files, which
// Excel reads. A row filled in then stays like the others.
func (t tableNow) asColumn(f string, row, col int) bool {
	calc := t.calculated()
	i := col - t.ref.C1
	if i < 0 || i >= len(calc) || calc[i] == "" || strings.Contains(f, "[@") {
		return false
	}
	mine, _ := formula.Pattern(f, row, col)
	column, _ := formula.Pattern(calc[i], t.ref.R1+t.headers, col)
	return mine == column
}

// qualifyWritten is Editor.qualifyWritten.
func (s *StreamEditor) qualifyWritten() error {
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		cells := s.edits[k]
		if len(cells) == 0 {
			continue
		}
		ts := s.tablesNow(sh.Name)
		for row, col := range s.changed.On(k).All() {
			c := cells[[2]int{row, col}]
			if c == nil || !strings.Contains(c.v.Formula, "[") {
				continue
			}
			var err error
			c.v.Formula, err = tableHere(ts, row, col).writtenFormula(sh.Name, row, col, c.v.Formula, c.v.Entered)
			if err != nil {
				return err
			}
		}
	}
	return nil
}

func tableHere(ts []tableNow, row, col int) *tableNow {
	for i := range ts {
		if ts[i].ref.Contains(row, col) {
			return &ts[i]
		}
	}
	return nil
}

// The streaming editor as one.

func (s *StreamEditor) tablesOf(sheet string) []tableNow { return s.tablesNow(sheet) }

// SetLike is Editor.SetLike.
func (s *StreamEditor) SetLike(sheet string, row, col, from int, v input.Value) error {
	if r, ok := s.rowThen(sheet, from); ok {
		if _, legacy := legacyArray(s.wb.Sheet(sheet), r, col); legacy {
			return errUpgrade // an array, as the full editor writes one
		}
	}
	v.Plain = s.cellNow(sheet, from, col).Formula != "" && !s.spilling(sheet, from, col)
	return s.Set(sheet, row, col, v)
}

func (s *StreamEditor) note(what string) { s.did = append(s.did, what) }

func (s *StreamEditor) formulaNow(sheet string, row, col int) string {
	return s.cellNow(sheet, row, col).Formula
}

func (s *StreamEditor) contentNow(sheet string, row, col int) bool {
	c := s.cellNow(sheet, row, col)
	return !c.IsEmpty()
}

func (s *StreamEditor) typedNow(sheet string, row, col int) (input.Value, bool) {
	if c := s.edit(sheet, row, col); c != nil && c.fresh {
		return c.v, true
	}
	return input.Value{}, false
}

// growAll is Editor.growAll; errUpgrade where a table takes in a column, or
// a row below one written in this session.
func (s *StreamEditor) growAll() error {
	s.unfilled = nil
	for _, sh := range s.wb.Sheets {
		if len(s.edits[strings.ToLower(sh.Name)]) == 0 {
			continue
		}
		for _, t := range s.tablesNow(sh.Name) {
			if typedBeside(s, sh.Name, t) > 0 {
				return errUpgrade
			}
		}
		err := growTables(s, sh.Name, func(body grid.Range, n int) error {
			if s.ungrown == nil {
				s.ungrown = s.checkpoint()
			}
			for pos := range s.edits[strings.ToLower(sh.Name)] {
				if pos[0] == body.R2 && pos[1] >= body.C1 && pos[1] <= body.C2 {
					return errUpgrade // the look handed down is not the file's
				}
			}
			s.ExtendTable(sh.Name, body, n)
			op := s.ops[len(s.ops)-1]
			for k, cells := range s.edits {
				home := k
				if h := s.wb.Sheet(k); h != nil {
					home = h.Name
				}
				for _, c := range cells {
					if c.v.Formula != "" {
						c.v.Formula = op.formula(c.v.Formula, home)
					}
				}
			}
			return nil
		})
		if err != nil {
			return err
		}
		s.unfilled = append(s.unfilled, notFilled(s, sh.Name)...)
	}
	return nil
}
