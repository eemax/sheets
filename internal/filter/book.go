package filter

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
)

// On is a filter as it stands on a sheet: the sheet's own, or an Excel table's.
type On struct {
	*Filter
	Table string // "" for the sheet's own
	sheet *grid.Sheet
	wb    *grid.Workbook
}

// Of lists the filters of a sheet that has any, its own first.
func Of(wb *grid.Workbook, s *grid.Sheet) []On {
	var out []On
	add := func(data, table string, r grid.Range) {
		f := &Filter{Ref: r}
		if data != "" {
			if got, err := Parse(data); err == nil {
				f = got
			}
		}
		out = append(out, On{f, table, s, wb})
	}
	if s.Filter.R1 > 0 {
		add(s.FilterXML, "", s.Filter)
	}
	for _, t := range s.Tables {
		if t.Filter {
			r := t.Range
			r.R2 -= t.Totals
			add(t.FilterXML, t.Name, r)
		}
	}
	return out
}

// Target is what the filter command calls it.
func (o On) Target() string {
	if o.Table != "" {
		return words.Quote(o.Table)
	}
	return words.Quote(o.sheet.Name)
}

// InUse lists those something is chosen in.
func InUse(wb *grid.Workbook, s *grid.Sheet) []On {
	if !s.Filtered() {
		return nil
	}
	return slices.DeleteFunc(Of(wb, s), func(o On) bool { return !o.Active() })
}

// Rows are the filter's data rows; none for a header alone.
func (f *Filter) Rows() grid.Range {
	r := f.Ref
	r.R1++
	return r
}

// Counts are how many rows the filter has, and how many of them show.
func (o On) Counts() (rows, shown int) { return CountRows(o.sheet, o.Rows()) }

// CountRows counts rows, and those that show.
func CountRows(s *grid.Sheet, r grid.Range) (rows, shown int) {
	if r.Empty() {
		return 0, 0
	}
	rows = r.Rows()
	shown = rows
	for _, h := range s.HiddenRows {
		shown -= max(0, min(h.To, r.R2)-max(h.From, r.R1)+1)
	}
	return rows, shown
}

// Label is the header of a column of the filter, or its letter.
func (o On) Label(id int) string { return Label(o.wb, o.sheet, o.Ref.R1, o.Ref.C1+id) }

// Label is what a header cell shows on one line, or its column's letter.
func Label(wb *grid.Workbook, s *grid.Sheet, row, col int) string {
	c, _ := CellOf(wb, wb.Value(s, row, col))
	if l := strings.Join(strings.Fields(c.Shown), " "); l != "" {
		return l
	}
	return grid.ColName(col)
}

// Words say what is chosen: "State = Open; Units > 100".
func (o On) Words() string {
	var out []string
	for _, c := range o.Columns {
		if c.Active() {
			out = append(out, o.Label(c.ID)+" "+o.ColumnWords(c))
		}
	}
	return strings.Join(out, "; ")
}

// ColumnWords say one column's choice.
func (o On) ColumnWords(c Column) string {
	dated := false
	r := o.Rows()
	for row := r.R1; row <= min(r.R2, r.R1+200) && !dated; row++ {
		if v := o.sheet.At(row, r.C1+c.ID); v != nil && v.Kind == grid.Number && int(v.Fmt) < len(o.wb.Formats) {
			k := o.wb.Formats[v.Fmt].Kind
			dated = k == grid.Date || k == grid.DateTime
		}
	}
	return c.Words(dated, o.wb.Date1904)
}

// CellOf is a cell as a filter sees it; false where its value is not known.
func CellOf(wb *grid.Workbook, c *grid.Cell) (Cell, bool) {
	if c == nil {
		return Cell{}, true
	}
	if c.Pending || c.Unprefixed {
		return Cell{}, false
	}
	out := Cell{Kind: c.Kind, Num: c.Num, Text: c.Text, Shown: c.Text}
	switch c.Kind {
	case grid.Bool:
		out.Shown = map[bool]string{true: "TRUE", false: "FALSE"}[c.Bool]
	case grid.Number:
		f := grid.Format{Code: "General"}
		if int(c.Fmt) < len(wb.Formats) && wb.Formats[c.Fmt].Code != "" {
			f = wb.Formats[c.Fmt]
		}
		out.Shown = engine.FormatNumber(c.Num, f.Code, wb.Date1904)
		if f.Kind.IsTemporal() {
			p := engine.DatePartsOf(c.Num, f.Code)
			if clock := p.Hour || p.Minute || p.Second; p.Year || p.Month || p.Day || !clock {
				out.Dated = true
			} else {
				out.Timed = true
			}
			out.When = grid.SerialToTime(c.Num, wb.Date1904)
			if c.Num < 1 && !wb.Date1904 {
				out.When = out.When.AddDate(0, 0, 1) // Excel's 0 January 1900
			}
		}
	}
	return out, true
}

// Cells reads the filter's cells of one column. value gives a formula's result
// where the workbook holds none (nil: there is no other way to it).
func Cells(wb *grid.Workbook, s *grid.Sheet, r grid.Range, col int, value func(row, col int) (grid.Cell, bool)) ([]Cell, error) {
	var out []Cell
	var unknown []string
	for row := r.R1; row <= r.R2; row++ {
		c, ok := CellOf(wb, wb.Value(s, row, col))
		if !ok && value != nil {
			if v, known := value(row, col); known {
				if at := s.At(row, col); at != nil {
					v.Fmt = at.Fmt
				}
				v.Pending, v.Unprefixed = false, false
				c, ok = CellOf(wb, &v)
			}
		}
		if !ok {
			unknown = append(unknown, grid.CellName(row, col))
		}
		out = append(out, c)
	}
	if len(unknown) > 0 {
		more := ""
		if n := len(unknown) - 3; n > 0 {
			unknown, more = unknown[:3], fmt.Sprintf(" and %d more", n)
		}
		return nil, unjudged("the value of %s%s is not known: the sheets calculator cannot compute it, and Excel has not stored it", strings.Join(unknown, ", "), more)
	}
	return out, nil
}

// Judge tells which of the filter's rows its choices show.
func (o On) Judge(value func(row, col int) (grid.Cell, bool)) ([]bool, error) {
	r := o.Rows()
	if r.Empty() {
		return nil, nil
	}
	show := make([]bool, r.Rows())
	for i := range show {
		show[i] = true
	}
	for i := range o.Columns {
		c := &o.Columns[i]
		if !c.Active() {
			continue
		}
		if c.ID >= r.Cols() {
			return nil, unjudged("the file filters by column %d of %s, which has %d", c.ID+1, o.Ref, r.Cols())
		}
		cells, err := Cells(o.wb, o.sheet, r, r.C1+c.ID, value)
		if err != nil {
			return nil, err
		}
		in, err := c.Shows(cells)
		if err != nil {
			return nil, fmt.Errorf("%s: %w", o.Label(c.ID), err)
		}
		for k := range show {
			show[k] = show[k] && in[k]
		}
	}
	return show, nil
}

// Stale tells which rows would come to show, and which to hide, were the filter
// applied anew. ok is false where sheets cannot tell.
func (o On) Stale() (show, hide []int, ok bool) {
	in, err := o.Judge(nil)
	if err != nil {
		return nil, nil, false
	}
	r := o.Rows()
	for i, yes := range in {
		if row := r.R1 + i; yes && o.sheet.RowHidden(row) {
			show = append(show, row)
		} else if !yes && !o.sheet.RowHidden(row) {
			hide = append(hide, row)
		}
	}
	return show, hide, true
}

// Over is a filter not yet in the file, over a sheet's cells.
func Over(wb *grid.Workbook, s *grid.Sheet, table string, f *Filter) On { return On{f, table, s, wb} }

// RefOr is the filter's range, or another where there is no filter.
func (f *Filter) RefOr(r grid.Range) grid.Range {
	if f == nil {
		return r
	}
	return f.Ref
}

// Says is a filter in few words: "State = Open · 4 of 8 rows shown".
func (o On) Says() string {
	rows, shown := o.Counts()
	what := "rows"
	if rows == 1 {
		what = "row"
	}
	return fmt.Sprintf("%s · %d of %d %s shown", o.Words(), shown, rows, what)
}

// ByHand are the hidden rows no filter in use is over: hidden by hand, or folded.
func ByHand(wb *grid.Workbook, s *grid.Sheet) []grid.Run {
	out := s.HiddenRows
	for _, o := range InUse(wb, s) {
		r := o.Rows()
		var left []grid.Run
		for _, h := range out {
			if a := (grid.Run{From: h.From, To: min(h.To, r.R1-1)}); a.From <= a.To {
				left = append(left, a)
			}
			if a := (grid.Run{From: max(h.From, r.R2+1), To: h.To}); a.From <= a.To {
				left = append(left, a)
			}
		}
		out = left
	}
	return out
}

// StaleWords say which rows no longer stand as their filter would have them:
// those it would show, and those it would hide.
func StaleWords(show, hide []int) string {
	list := func(rows []int) (string, bool) {
		var refs []string
		var runs []grid.Run
		for _, r := range rows {
			runs = grid.AddRun(runs, r, r)
		}
		for i, r := range runs {
			if i == 5 {
				refs[4] += fmt.Sprintf(" and %d more", len(runs)-5)
				break
			}
			if r.From == r.To {
				refs = append(refs, fmt.Sprint(r.From))
			} else {
				refs = append(refs, fmt.Sprintf("%d:%d", r.From, r.To))
			}
		}
		if len(rows) == 1 {
			return "row " + refs[0], true
		}
		return "rows " + strings.Join(refs, ", "), false
	}
	var says []string
	if len(hide) > 0 {
		s, one := list(hide)
		says = append(says, s+map[bool]string{true: " shows but no longer meets the filter", false: " show but no longer meet the filter"}[one])
	}
	if len(show) > 0 {
		s, one := list(show)
		it := "it"
		if len(hide) == 0 {
			it = "the filter"
		}
		says = append(says, s+map[bool]string{true: " meets " + it + " and is hidden", false: " meet " + it + " and are hidden"}[one])
	}
	return strings.Join(says, "; ")
}
