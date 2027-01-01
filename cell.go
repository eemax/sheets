package sheets

import (
	"cmp"
	"iter"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Kind is what a cell holds.
type Kind string

const (
	Empty   Kind = ""
	Text    Kind = "text"
	Number  Kind = "number" // dates and times too, as Excel has them
	Bool    Kind = "bool"
	Error   Kind = "error"
	Picture Kind = "picture"
)

// A Cell is what one cell holds: a value, or a formula and its result.
type Cell struct {
	Kind      Kind
	Text      string // a text, a picture description, or an error's code (#DIV/0!)
	PictureID string // image content fingerprint, empty when not known
	Number    float64
	Bool      bool
	// Formula is as Excel shows it, "=SUM(B2:B9)"; "" where there is none.
	Formula string
	// Unknown: the formula's result cannot be told without Excel. Kind is Empty.
	Unknown bool
	// Format is the cell's number format: "" for General, 0.00, yyyy-mm-dd.
	Format string

	format   grid.Format
	date1904 bool
}

// String gives the value plainly, as `sheets read` does: ISO dates, numbers
// without separators, and "?" for a result that is not known.
func (c Cell) String() string {
	if c.Unknown {
		return "?"
	}
	g := c.grid()
	return grid.Display(&g, c.format, c.date1904)
}

// Shown gives the value as Excel shows it, by the cell's number format.
func (c Cell) Shown() string {
	if c.Kind != Number || c.Unknown {
		return c.String()
	}
	return engine.FormatNumber(c.Number, c.Format, c.date1904)
}

func (c Cell) grid() grid.Cell {
	if c.Kind == Picture {
		c.Text = c.PictureID + ":" + c.Text
	}
	return grid.Cell{Kind: kindOf[c.Kind], Text: c.Text, Num: c.Number, Bool: c.Bool}
}

var kinds = map[grid.Kind]Kind{grid.Empty: Empty, grid.Text: Text, grid.Number: Number, grid.Bool: Bool, grid.Error: Error, grid.Picture: Picture}
var kindOf = map[Kind]grid.Kind{Empty: grid.Empty, Text: grid.Text, Number: grid.Number, Bool: grid.Bool, Error: grid.Error, Picture: grid.Picture}

// grid is the workbook's cells, shared and never changed.
func (w *Workbook) grid() (*grid.Workbook, error) {
	if w.state == nil {
		return &grid.Workbook{}, nil
	}
	if w.kind == "xlsx" {
		return w.state.Grid()
	}
	w.values.Lock()
	defer w.values.Unlock()
	if w.values.csv == nil && w.values.err == nil {
		data, err := w.state.Data()
		if err != nil {
			return nil, err
		}
		csv, err := func() (wb *grid.Workbook, err error) {
			defer fault.Caught(&err)
			fault.At("cells of a .csv file")
			return book.OpenKnown(w.name, data, w.state.Manner())
		}()
		begun := w.values.reading != nil && w.values.reading.Swap(false)
		if !begun && !w.values.tries.Keep(err) {
			return nil, err // who asks next has it read again
		}
		w.values.csv, w.values.err = csv, err
	}
	return w.values.csv, w.values.err
}

func (w *Workbook) cellAt(wb *grid.Workbook, sh *grid.Sheet, row, col int) Cell {
	return w.cell(wb, sh.Name, sh.At(row, col), row, col)
}

// cell is a cell of the grid. A formula without a result, or with one that is
// out of date, is worked out now, once.
func (w *Workbook) cell(wb *grid.Workbook, sheet string, c *grid.Cell, row, col int) (out Cell) {
	if c == nil {
		return Cell{}
	}
	defer w.met(func() {
		out = Cell{Unknown: true}
		if c.Formula != "" {
			out.Formula = "=" + strings.TrimPrefix(c.Formula, "=")
		}
	})
	fault.At("a cell")
	if c.Pending {
		w.values.Lock()
		defer w.values.Unlock()
		own, err := w.workedOut()
		must(err)
		if own != nil {
			if s := own.Sheet(sheet); s != nil {
				c = own.Value(s, row, col)
			}
		}
	}
	f := wb.FormatOf(c)
	out = Cell{Kind: kinds[c.Kind], Text: c.Text, Number: c.Num, Bool: c.Bool, Format: f.Code, format: f, date1904: wb.Date1904}
	if c.Kind == grid.Picture {
		out.PictureID, out.Text = c.PictureInfo()
	}
	if c.Formula != "" {
		out.Formula = "=" + formula.Unmarked(c.Formula)
	}
	if c.Pending {
		out.Kind, out.Text, out.Number, out.Bool, out.Unknown = Empty, "", 0, false, true
	}
	if out == (Cell{date1904: true}) {
		return Cell{} // memory may hold one that was emptied, or none: either way there is none
	}
	return out
}

// Sheets lists the workbook's sheets, in order.
func (w *Workbook) Sheets() (names []string) {
	defer w.met(nil)
	switch {
	case w.state != nil && w.kind == "xlsx":
		names, err := w.state.Names()
		must(err)
		return names
	case w.state != nil && w.values.reading != nil:
		return []string{w.csvSheet()}
	}
	wb, err := w.grid()
	if err != nil {
		must(err)
		return nil
	}
	return wb.SheetNames()
}

// Cell gives one cell; an empty one where the workbook has none.
func (w *Workbook) Cell(p Place) (c Cell) {
	defer w.met(func() { c = Cell{Unknown: true} })
	if p.Row < 1 || p.Col < 1 {
		return Cell{}
	}
	if wb, name, cells, ok := w.row(p.Sheet, p.Row); ok {
		if p.Col > len(cells) {
			return Cell{}
		}
		if c := &cells[p.Col-1]; w.state.EarlyValue(name, p.Row, p.Col, c) {
			return w.cell(wb, name, c, p.Row, p.Col)
		}
	}
	wb, err := w.grid()
	if err != nil {
		must(err)
		return Cell{}
	}
	sh := wb.Sheet(p.Sheet)
	if sh == nil {
		return Cell{}
	}
	return w.cellAt(wb, sh, p.Row, p.Col)
}

// Used is the block around the cells of a sheet that hold something; Row2 is 0
// when none does.
func (w *Workbook) Used(sheet string) (a Area) {
	defer w.met(func() { a = Area{Sheet: sheet} })
	wb, err := w.grid()
	if err != nil {
		must(err)
		return Area{Sheet: sheet}
	}
	sh := wb.Sheet(sheet)
	if sh == nil {
		return Area{Sheet: sheet}
	}
	used := areaOf(sh.Name, sh.Used())
	if used.Row2 < used.Row1 {
		return Area{Sheet: sh.Name}
	}
	return used
}

// whole is grid for Cells, where a fault is kept for Fault: one of the program's own, in
// what it does with a cell, is not to be met there.
func (w *Workbook) whole() (wb *grid.Workbook) {
	defer w.met(nil)
	wb, err := w.grid()
	if err != nil {
		must(err)
		return nil
	}
	return wb
}

// Cells goes through the cells of an area that hold something, row by row.
func (w *Workbook) Cells(a Area) iter.Seq2[Place, Cell] {
	return func(yield func(Place, Cell) bool) {
		first := max(a.Row1, 1)
		for ; first <= a.Row2; first++ { // while the workbook is read
			wb, name, cells, ok := w.row(a.Sheet, first)
			if !ok {
				break
			}
			if len(cells) == 0 && first > w.state.EarlyEnd(a.Sheet) {
				return
			}
			for col := max(a.Col1, 1); col <= min(a.Col2, len(cells)); col++ {
				c := &cells[col-1]
				if c.IsEmpty() {
					continue
				}
				at := Place{name, first, col}
				seen := Cell{}
				if w.state.EarlyValue(name, first, col, c) {
					seen = w.cell(wb, name, c, first, col)
				} else {
					seen = w.Cell(at)
				}
				if !yield(at, seen) {
					return
				}
			}
		}
		if first > a.Row2 {
			return
		}
		wb := w.whole()
		if wb == nil {
			return
		}
		sh := wb.Sheet(a.Sheet)
		if sh == nil {
			return
		}
		for row := first; row <= min(a.Row2, sh.Rows()); row++ {
			for col := max(a.Col1, 1); col <= min(a.Col2, sh.RowLen(row)); col++ {
				if c := sh.At(row, col); c == nil || c.IsEmpty() {
					continue
				}
				if !yield(Place{sh.Name, row, col}, w.cellAt(wb, sh, row, col)) {
					return
				}
			}
		}
	}
}

// At reads a place as people write it: "Costs!B4", "'Net prices'!B4", "Costs!4:4",
// "Costs!B:B", "Costs". false when it is none, or more than one cell or line.
func At(ref string) (Place, bool) {
	a, ok := Over(ref)
	if !ok {
		return Place{}, false
	}
	p := Place{a.Sheet, a.Row1, a.Col1}
	rows, cols := a.Row1 == 1 && a.Row2 == MaxRows, a.Col1 == 1 && a.Col2 == MaxCols
	if rows {
		p.Row = 0
	}
	if cols {
		p.Col = 0
	}
	return p, (rows || a.Row1 == a.Row2) && (cols || a.Col1 == a.Col2)
}

// Over reads an area as people write it: "Costs!B2:C9", "Costs!B:C", or a
// sheet's name for all of it.
func Over(ref string) (Area, bool) {
	sheet, cells := ref, ""
	if i := strings.LastIndex(ref, "!"); i >= 0 {
		sheet, cells = ref[:i], ref[i+1:]
	}
	if len(sheet) > 1 && sheet[0] == '\'' && sheet[len(sheet)-1] == '\'' {
		sheet = strings.ReplaceAll(sheet[1:len(sheet)-1], "''", "'")
	}
	if sheet == "" {
		return Area{}, false
	}
	if cells == "" {
		return Area{sheet, 1, 1, MaxRows, MaxCols}, !strings.HasSuffix(ref, "!")
	}
	r, err := grid.ParseRange(strings.ReplaceAll(cells, "$", ""))
	if err != nil {
		return Area{}, false
	}
	return areaOf(sheet, r), true
}

// Reads tells which cells the formula of a cell reads, itself: none when it has
// no formula. all is false when it may read others too, which only computing it
// tells (as OFFSET and INDIRECT do), or reads another workbook.
func (w *Workbook) Reads(p Place) (areas []Area, all bool) {
	defer w.met(func() { areas, all = nil, false })
	if w.state == nil || w.kind != "xlsx" {
		return nil, true
	}
	wb, err := w.grid()
	if err != nil {
		must(err)
		return nil, false
	}
	refs, all := w.state.Reads(p.Sheet, p.Row, p.Col)
	for _, r := range refs {
		if sh := wb.Sheet(r.Sheet); sh != nil {
			areas = append(areas, areaOf(sh.Name, r.Range))
		}
	}
	return areas, all
}

// Why tells why the result of a cell's formula is not known, in the words of the
// command check, and which cell that comes from: this one, or one it reads, by
// however many steps. says is "" where the result is known, or there is no formula.
//
// Once the cell was asked for (Cell) this is looked up, in microseconds, whatever the
// size of the workbook. Asked first, it goes through the formulas the cell stands on
// alone, in milliseconds; of a total over thousands up to the first that is unknown,
// where it is known already that no formulas read each other in a circle: after Ready,
// or a Run. Only where that finds none among the first thousands are all gone through,
// as Cell does.
//
// A formula Excel does not allow, such as one inside another's array, has its
// reason too, though Cell gives what it comes to.
func (w *Workbook) Why(p Place) (says string, from Place) {
	defer w.met(func() { says, from = "", Place{} })
	if w.state == nil || w.kind != "xlsx" || p.Row < 1 || p.Col < 1 {
		return "", Place{}
	}
	wb, err := w.grid()
	if err != nil {
		must(err)
		return "", Place{}
	}
	w.values.Lock()
	defer w.values.Unlock()
	if w.values.worked != nil {
		wb = w.values.worked
	}
	says, at := xlsx.WhyUnknown(wb, p.Sheet, p.Row, p.Col, w.state.Acyclic)
	if says == "" {
		return "", Place{}
	}
	if sh := wb.Sheet(at.Sheet); sh != nil {
		at.Sheet = sh.Name
	}
	return says, Place{at.Sheet, at.Row, at.Col}
}

// ReadBy tells which formulas read a cell, themselves. maybe are those of which
// that cannot be told.
func (w *Workbook) ReadBy(p Place) (readers, maybe []Place) {
	defer w.met(func() { readers, maybe = nil, nil })
	if w.state == nil || w.kind != "xlsx" {
		return nil, nil
	}
	wb, err := w.grid()
	if err != nil {
		must(err)
		return nil, nil
	}
	by, perhaps, err := w.state.ReadBy(p.Sheet, p.Row, p.Col)
	if err != nil {
		must(err)
		return nil, nil
	}
	order := map[string]int{}
	for i, sh := range wb.Sheets {
		order[sh.Name] = i
	}
	places := func(from []xlsx.CellAt) (out []Place) {
		for _, c := range from {
			if sh := wb.Sheet(c.Sheet); sh != nil {
				out = append(out, Place{sh.Name, c.Row, c.Col})
			}
		}
		slices.SortFunc(out, func(a, b Place) int {
			return cmp.Or(order[a.Sheet]-order[b.Sheet], a.Row-b.Row, a.Col-b.Col)
		})
		return slices.Compact(out)
	}
	return places(by), places(perhaps)
}
