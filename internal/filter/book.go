package filter

import (
	"fmt"
	"slices"
	"strconv"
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
func (o On) Label(id int) string { return Labels(o.wb, o.sheet, o.Ref)[id] }

// Labels are the headers of a filter's columns. One that several columns have
// comes with its letter: Amount (C).
func Labels(wb *grid.Workbook, s *grid.Sheet, r grid.Range) []string {
	out := make([]string, r.Cols())
	seen := map[string]int{}
	for i := range out {
		out[i] = Label(wb, s, r.R1, r.C1+i)
		seen[strings.ToLower(out[i])]++
	}
	for i, l := range out {
		if seen[strings.ToLower(l)] > 1 {
			out[i] = l + " (" + grid.ColName(r.C1+i) + ")"
		}
	}
	return out
}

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
func (o On) ColumnWords(c Column) string { return c.Words(o.dated(c), o.wb.Date1904) }

// Conditions are ways to say one column's choice whole, for Build to read. What it
// makes of them may still be another: that is for the caller to see.
func (o On) Conditions(c Column) []string {
	dated := o.dated(c)
	out := []string{c.words(dated, o.wb.Date1904, 0, false)}
	if len(c.Values)+len(c.Tests) > 0 {
		out = append(out, c.words(dated, o.wb.Date1904, 0, true))
	}
	return out
}

// dated tells whether the numbers of a column's choice are dates.
func (o On) dated(c Column) bool {
	dated, numbers := false, false
	r := o.Rows()
	for row := r.R1; row <= min(r.R2, r.R1+200) && !dated; row++ {
		if v := o.sheet.At(row, r.C1+c.ID); v != nil && v.Kind == grid.Number {
			numbers = true
			if int(v.Fmt) < len(o.wb.Formats) {
				k := o.wb.Formats[v.Fmt].Kind
				dated = k == grid.Date || k == grid.DateTime
			}
		}
	}
	// Over texts alone, a number of this century's days was a date to who wrote it.
	if !numbers && len(c.Tests) > 0 {
		dated = !slices.ContainsFunc(c.Tests, func(t Test) bool {
			n, err := strconv.ParseFloat(t.Val, 64)
			return err == nil && (n < 36526 || n > 73050)
		})
	}
	return dated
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
		if int(c.Fmt) < len(wb.Formats) && wb.Formats[c.Fmt].Code == "" && wb.Formats[c.Fmt].Kind != grid.General {
			// Of a CSV file, which has no formats: it shows what is written there.
			f = wb.Formats[c.Fmt]
			out.Shown = grid.Display(c, f, wb.Date1904)
			f.Code = map[grid.FormatKind]string{grid.Date: "yyyy-mm-dd", grid.DateTime: "yyyy-mm-dd hh:mm:ss", grid.Time: "hh:mm:ss"}[f.Kind]
			if f.Elapsed != grid.NotElapsed {
				f.Code = f.Elapsed.Code(true)
			}
		} else {
			out.Shown = engine.FormatNumber(c.Num, f.Code, wb.Date1904)
		}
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
	out := make([]Cell, max(0, r.Rows()))
	asked := make([]bool, len(out))
	_ = inParts(len(out), func(from, to int) error {
		for i := from; i < to; i++ {
			c, ok := CellOf(wb, s.At(r.R1+i, col))
			out[i], asked[i] = c, !ok
		}
		return nil
	})
	var unknown []string
	for i := range out {
		if !asked[i] {
			continue
		}
		// One at a time: working out a result may give others theirs.
		row := r.R1 + i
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
		out[i] = c
	}
	if len(unknown) > 0 {
		cells := unknown
		more := ""
		if n := len(unknown) - 3; n > 0 {
			unknown, more = unknown[:3], fmt.Sprintf(" and %d more", n)
		}
		return nil, &grid.UnknownCells{Sheet: s.Name, Cells: cells, Err: unjudged("the value of %s%s is not known: the sheets calculator cannot compute it, and Excel has not stored it", strings.Join(unknown, ", "), more)}
	}
	return out, nil
}

// Judge tells which of the filter's rows its choices show.
func (o On) Judge(value func(row, col int) (grid.Cell, bool)) ([]bool, error) {
	return o.JudgeBy(func(col int) ([]Cell, error) { return Cells(o.wb, o.sheet, o.Rows(), col, value) })
}

// JudgeBy is Judge over cells read by the caller.
func (o On) JudgeBy(cells func(col int) ([]Cell, error)) ([]bool, error) {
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
		cells, err := cells(r.C1 + c.ID)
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

// MovedWords say which of rows r1 to r2 show now and did not, and the other way:
// "row 3 shows now, row 2 no longer shows"; "" where the same rows show.
func MovedWords(was, now []grid.Run, r1, r2 int) string {
	came, went := differ(within(was, r1, r2), within(now, r1, r2)), differ(within(now, r1, r2), within(was, r1, r2))
	return movedWords(came, went)
}

// differ gives the lines in a that are not in b.
func differ(a, b []grid.Run) (out []int) {
	at := 0
	for _, r := range a {
		for n := r.From; n <= r.To; n++ {
			for at < len(b) && b[at].To < n {
				at++
			}
			if at == len(b) || b[at].From > n {
				out = append(out, n)
			}
		}
	}
	return out
}

func movedWords(came, went []int) string {
	var says []string
	if len(came) > 0 {
		s, one := rowList(came)
		says = append(says, s+map[bool]string{true: " shows now", false: " show now"}[one])
	}
	if len(went) > 0 {
		s, one := rowList(went)
		says = append(says, s+map[bool]string{true: " no longer shows", false: " no longer show"}[one])
	}
	return strings.Join(says, ", ")
}

// PairedWords is MovedWords between two files, over the pairs of rows that are the
// same in both; the rows are named as the second has them.
func PairedWords(pairs [][2]int, was, now func(row int) bool) string {
	var came, went []int
	for _, p := range pairs {
		switch a, b := was(p[0]), now(p[1]); {
		case a && !b:
			came = append(came, p[1])
		case b && !a:
			went = append(went, p[1])
		}
	}
	return movedWords(came, went)
}

// rowList names rows, the first few runs of them; one tells that there is one.
func rowList(rows []int) (said string, one bool) {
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

// StaleWords say which rows no longer stand as their filter would have them:
// those it would show, and those it would hide.
func StaleWords(show, hide []int) string {
	var says []string
	if len(hide) > 0 {
		s, one := rowList(hide)
		says = append(says, s+map[bool]string{true: " shows but no longer meets the filter", false: " show but no longer meet the filter"}[one])
	}
	if len(show) > 0 {
		s, one := rowList(show)
		it := "it"
		if len(hide) == 0 {
			it = "the filter"
		}
		says = append(says, s+map[bool]string{true: " meets " + it + " and is hidden", false: " meet " + it + " and are hidden"}[one])
	}
	return strings.Join(says, "; ")
}
