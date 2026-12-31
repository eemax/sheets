package xlsx

import (
	"cmp"
	"reflect"
	"slices"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/style"
	"github.com/eemax/sheets/internal/work"
)

// Clearing removes defaults as well as individual cell styles. Report the
// lines for protection and hidden-cell checks without expanding them.
type clearedLooks struct {
	cells      *CellSet
	rows, cols []grid.Run
}

// A whole column is a default, not a million cells. SetColStyle would also
// give its look to every row through the last, overwriting the cells' own
// looks. Instead change the defaults in the sheet's head, and lay the look
// separately over the cells already there. A nil look is clear --format.
func (st *styler) columns(sheet string, r grid.Range, l *Look, cleared *clearedLooks) ([]float64, error) {
	_, ws, err := worksheetIn(st.f.beside(), sheet)
	if err != nil {
		return nil, err
	}
	before := columnDefaults(ws)
	change := l == nil || l.CellStyle()
	after := make([]int, r.C2+1)
	var widths []float64
	if l != nil && (l.Width < 0 || l.Width == 0 && l.NumFmt != "") {
		widths = make([]float64, r.C2+1)
	}
	// An outline or inside horizontal lines can make the first and
	// last rows different from the default.
	ends := false
	if l != nil {
		for _, b := range l.Borders {
			ends = ends || b.Sides == "outline" || b.Sides == "inner" || b.Sides == "horizontal"
		}
		for col := r.C1; col <= r.C2; col++ {
			id := before[col].id
			if change {
				id, err = st.restyle(id, l, edgesAt(r, 2, col))
				if err != nil {
					return nil, err
				}
			}
			after[col] = id
		}
	}
	// With every column selected, change a row default once too,
	// rather than giving it 16,384 exceptions.
	var whole func(row, id int) (int, error)
	if r.OpenRight() && change && (l == nil || len(l.Borders) == 0) {
		whole = func(row, id int) (int, error) {
			if l == nil {
				cleared.rows = grid.AddRun(cleared.rows, row, row)
				return -1, nil
			}
			return st.restyle(id, l, 0)
		}
	}
	plain := 0
	err = st.f.columnCells(sheet, ws, r, ends, whole, func(row, col, own, line int, value bool) error {
		if change {
			cur, under := before[col].id, after[col]
			if line >= 0 {
				cur, under = line, line
			}
			cur = cmp.Or(own, cur)
			id := 0
			if l != nil {
				var err error
				id, err = st.restyle(cur, l, edgesAt(r, row, col))
				if err != nil {
					return err
				}
			} else if cur != 0 {
				cleared.cells.Add(row, col)
			}
			// A zero style inherits. Use an explicit plain format only
			// when the cell must differ from the line beneath it.
			if !value && id == under {
				id = 0
			} else if id == 0 && under != 0 {
				if plain == 0 {
					plain = newXfs(st.f.beside()).plain()
				}
				id = plain
			}
			if id != own {
				if err := st.f.styleOver(sheet, grid.Range{R1: row, R2: row, C1: col, C2: col}, id); err != nil {
					return err
				}
			}
		}
		if widths != nil && value {
			if v, err := st.f.GetCellValue(sheet, grid.CellName(row, col)); err == nil && v != "" {
				widths[col] = max(widths[col], style.TextWidth(v))
			}
		}
		return nil
	})
	if err != nil {
		return nil, err
	}
	different := false
	for col := r.C1; col <= r.C2; col++ {
		if before[col].id != after[col] {
			if cleared != nil {
				cleared.cols = grid.AddRun(cleared.cols, col, col)
			}
			before[col].id = after[col]
			different = true
		}
	}
	if different {
		st.f.setColumnLooks(sheet, ws, before)
	}
	return widths, nil
}

// A whole column can land on another column or its first cell. Pasting
// into a bounded rectangle or below the first row only sets cell looks.
func pasteColumns(src, at grid.Range) bool {
	return src.OpenDown() && !src.OpenRight() && (at.OpenDown() || at.R1 == 1 && at.Rows() == 1 && at.Cols() == 1)
}

// Only a column's own record follows its default. Other records travel
// with the cells actually pasted, as before.
func styleArea(r, area grid.Range, columns bool) grid.Range {
	if columns && area.OpenDown() {
		r.R2 = grid.MaxRows
	}
	return r
}

// pasteColumnLooks works from a snapshot so overlapping moves and tiled
// copies read the original defaults. Widths and other settings stay put.
func (e *Editor) pasteColumnLooks(from string, src grid.Range, to string, targets []grid.Range, move bool, res *RangeResult) error {
	_, ws, err := worksheetIn(e.f.beside(), from)
	if err != nil {
		return err
	}
	defaults := columnDefaults(ws)
	was := slices.Clone(defaults[src.C1 : src.C2+1])
	changed, reported := false, false
	set := func(sheet string, r grid.Range, cut bool) error {
		diff := false
		for i, d := range was {
			col := r.C1 + i
			if cut {
				d.id = 0
			}
			if defaults[col].id != d.id {
				defaults[col].id = d.id
				diff = true
			}
		}
		if diff {
			r.R2 = grid.MaxRows
			if err := e.checkPivot(sheet, r); err != nil {
				return err
			}
			e.give(sheet, r)
			if !reported {
				res.Notes = append(res.Notes, "the column defaults went with the cells, including the look below the data")
				reported = true
			}
			changed = true
		}
		return nil
	}
	if move {
		if err := set(from, src, true); err != nil {
			return err
		}
	}
	if from != to {
		if changed {
			e.f.setColumnLooks(from, ws, defaults)
		}
		_, ws, err = worksheetIn(e.f.beside(), to)
		if err != nil {
			return err
		}
		defaults, changed = columnDefaults(ws), false
	}
	for _, r := range targets {
		if err := set(to, r, false); err != nil {
			return err
		}
	}
	if changed {
		e.f.setColumnLooks(to, ws, defaults)
	}
	return nil
}

// columnCells visits values and cell formats in order, plus the intersections
// where a row format would otherwise win. Both row stores fill gaps before
// a row's last cell: those gaps must not become cells of the saved file.
func (x *sheetFile) columnCells(sheet string, ws reflect.Value, r grid.Range, ends bool, whole func(row, id int) (int, error), visit func(row, col, own, line int, value bool) error) error {
	s := x.on(sheet)
	var rows reflect.Value
	var n int
	if s != nil {
		n = max(len(s.looks), s.sh.Rows())
	} else {
		rows = x.sheetData(ws).FieldByName("Row")
		n = rows.Len()
	}
	for row := 1; row <= n || ends && row == 1; row++ {
		if row&255 == 0 {
			work.Poll()
		}
		var cells reflect.Value
		var looks []int32
		var values []grid.Cell
		last, line := 0, -1
		if s != nil {
			l := s.look(row)
			looks, values = l.cells, s.sh.Row(row)
			last, line = max(len(looks), len(values)), int(l.style)
		} else if row <= n {
			rec := rows.Index(row - 1)
			cells = rec.FieldByName("C")
			last = cells.Len()
			if !rec.FieldByName("CustomFormat").IsZero() {
				line = int(rec.FieldByName("S").Int())
			}
		}
		if line >= 0 && whole != nil {
			id, err := whole(row, line)
			if err != nil {
				return err
			}
			if s != nil {
				s.ownLook(row, 0).style = int32(id)
			} else {
				rec := rows.Index(row - 1)
				rec.FieldByName("S").SetInt(int64(max(id, 0)))
				if id < 0 {
					rec.FieldByName("CustomFormat").SetZero()
				}
			}
			line = id
		}
		edge := ends && (row == 1 || row == grid.MaxRows)
		cross := line >= 0 && whole == nil || edge
		if cross {
			last = r.C2
		}
		for col := r.C1; col <= min(last, r.C2); col++ {
			own, value := 0, false
			if s != nil {
				if col <= len(looks) {
					own = max(0, int(looks[col-1]))
				}
				value = col <= len(values) && !values[col-1].IsEmpty()
			} else if cells.IsValid() && col <= cells.Len() {
				c := cells.Index(col - 1)
				own = int(c.FieldByName("S").Int())
				value = c.FieldByName("V").Len() != 0 || !c.FieldByName("F").IsNil() || c.FieldByName("T").Len() != 0
			}
			if own != 0 || value || cross {
				if err := visit(row, col, own, line, value); err != nil {
					return err
				}
			}
		}
	}
	if ends && n < grid.MaxRows {
		for col := r.C1; col <= r.C2; col++ {
			if err := visit(grid.MaxRows, col, 0, -1, false); err != nil {
				return err
			}
		}
	}
	return nil
}

// A columnDefault keeps where the rest of a column's settings come
// from: its entry in Cols, from one, or zero if it had none.
type columnDefault struct {
	source, id int
}

func columnDefaults(ws reflect.Value) []columnDefault {
	out := make([]columnDefault, grid.MaxCols+1)
	cols := ws.FieldByName("Cols")
	if cols.IsNil() {
		return out
	}
	list := cols.Elem().FieldByName("Col")
	for i := range list.Len() {
		c := list.Index(i)
		from, to := int(c.FieldByName("Min").Int()), int(c.FieldByName("Max").Int())
		id := int(c.FieldByName("Style").Int())
		for col := max(1, from); col <= min(grid.MaxCols, to); col++ {
			out[col] = columnDefault{i + 1, id}
		}
	}
	return out
}

// setColumnLooks splits a run only where its look changes. Preserve the
// entire original column (width, visibility, outline, ...), even on a split.
func (x *sheetFile) setColumnLooks(sheet string, ws reflect.Value, defaults []columnDefault) {
	if s := x.on(sheet); s != nil {
		s.cols = nil
	}
	cols := ws.FieldByName("Cols")
	if cols.IsNil() {
		cols.Set(reflect.New(cols.Type().Elem()))
	}
	list := cols.Elem().FieldByName("Col")
	out := reflect.MakeSlice(list.Type(), 0, list.Len()+2)
	for lo := 1; lo < len(defaults); {
		d, hi := defaults[lo], lo
		for hi+1 < len(defaults) && defaults[hi+1] == d {
			hi++
		}
		if d != (columnDefault{}) {
			c := reflect.New(list.Type().Elem()).Elem()
			if d.source > 0 {
				c.Set(list.Index(d.source - 1))
			} else {
				// Desktop Excel opens a col without width as hidden, even
				// without customWidth. Use its saved default for eight
				// characters where the sheet has no width of its own.
				width := 8.83203125
				if pr := ws.FieldByName("SheetFormatPr"); !pr.IsNil() {
					if w := pr.Elem().FieldByName("DefaultColWidth").Float(); w > 0 {
						width = w
					}
				}
				c.FieldByName("Width").Set(reflect.ValueOf(&width))
			}
			c.FieldByName("Min").SetInt(int64(lo))
			c.FieldByName("Max").SetInt(int64(hi))
			c.FieldByName("Style").SetInt(int64(d.id))
			out = reflect.Append(out, c)
		}
		lo = hi + 1
	}
	list.Set(out)
}
