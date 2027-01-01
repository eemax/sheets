package sheets

import (
	"errors"
	"fmt"

	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A Filter is a filter on a sheet: one the file has (Filters), or one only asked
// about (Workbook.Filter).
type Filter struct {
	Area Area // its header row, and the rows under it
	// Table is the Excel table it is on; "" for the sheet's own.
	Table      string
	Conditions []Condition
	// Rows are those that show, in order: under a filter the file has, as they stand
	// there; under one asked about, those that meet its conditions.
	Rows []int
	// Notes are what the filter command says beside: that no cell shows a value
	// asked for, that rows below were taken in.
	Notes []string

	of *Workbook
}

// A Condition is what is chosen in one column of a filter. To ask with one, its
// Words are enough: Condition{Words: "Units > 100"}.
type Condition struct {
	// Words are as `sheets filter` takes them, the column's header or letter
	// first. They are "" for a choice of a file's that no words say, such as the top
	// 12.5%, or a value no cell shows: such a Condition can be asked with only as Filters
	// gave it. What sheets does not judge (by colour, this month) is refused then too.
	Words string
	// Says is the condition for people, where the file has it: "Units > 100", "Due
	// this month". It leaves out the end of a long list.
	Says   string
	Column int    // the sheet's; of one Filters gave
	Header string // of that column

	own *filter.Column
}

// Filter tells which rows a filter would show, and changes nothing. It takes the
// target of `sheets filter` (a sheet, an Excel table, a range with its header row;
// "" for the first sheet) and its conditions, alone, as with --replace: what the file
// has chosen counts only where it is given too. Run with the same words then shows
// these rows, or the answer is the refusal, the same one. But a question may be of any
// range, where a sheet has one filter; and one without conditions gives every row (but
// one 0 high, which no filter shows).
//
//	w.Filter("Sales", sheets.Condition{Words: "Region in North, South"}, sheets.Condition{Words: "Units > 100"})
func (w *Workbook) Filter(target string, conditions ...Condition) (f *Filter, err error) {
	defer w.caught(&err)
	q, done, err := w.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	sheet, a, err := cli.AskFilter(q, target, asked(conditions))
	if err != nil {
		return nil, err
	}
	return &Filter{Area: areaOf(sheet, a.On.Ref), Table: a.On.Table, Conditions: conditions, Rows: a.Rows, Notes: a.Notes, of: w}, nil
}

// Filters are the filters a sheet has in the file, its own first, then those of its
// Excel tables; one with buttons and nothing chosen has no Conditions. Each condition is
// in words where they let the very same rows through. Where values changed since the
// filter was set, Rows are those that still show, as in Excel, and Filter with its
// Conditions gives those that would.
func (w *Workbook) Filters(sheet string) (fs []Filter, err error) {
	defer w.caught(&err)
	q, done, err := w.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	s := q.WB.Sheet(sheet)
	if s == nil {
		return nil, fmt.Errorf("no sheet %q", sheet)
	}
	var out []Filter
	for _, on := range filter.Of(q.WB, s) {
		f := Filter{Area: areaOf(s.Name, on.Ref), Table: on.Table, of: w}
		for _, c := range cli.Conditions(q, s.Name, on) {
			f.Conditions = append(f.Conditions, Condition{c.Words, c.Says, c.Col, c.Header, c.Own})
		}
		for row := on.Rows().R1; row <= on.Rows().R2; row++ {
			if !s.RowHidden(row) {
				f.Rows = append(f.Rows, row)
			}
		}
		out = append(out, f)
	}
	return out, nil
}

// A Choice is a line of the list a filter's button offers.
type Choice struct {
	// Shown is what the cells show; those that differ in case are one line, as in
	// Excel. Dates are listed by day, 2026-03-05, whatever they show.
	Shown string
	Rows  int // how many show it
	// Word says this line, and no other, in a condition's list. So
	// "State in " + a.Word + ", " + b.Word has these two. "" is rare: a text that reads
	// like a date beside that date.
	Word  string
	Day   bool // a date
	Blank bool // the line of the empty cells, which comes last
}

// Choices tells what the button of a column offers, in the order of a sort: every value
// of the rows that the conditions on other columns let through. Conditions on the
// column itself do not count, as in Excel. target is that of Filter, column a header
// or a letter.
func (w *Workbook) Choices(target, column string, conditions ...Condition) (offers []Choice, err error) {
	return w.ChoicesIn("", target, column, conditions...)
}

// ChoicesIn gives them in the order of a language, as OrderIn.
func (w *Workbook) ChoicesIn(language, target, column string, conditions ...Condition) (offers []Choice, err error) {
	defer w.caught(&err)
	q, done, err := w.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	list, err := cli.AskChoices(q, target, column, language, asked(conditions))
	if err != nil {
		return nil, err
	}
	out := make([]Choice, len(list))
	for i, c := range list {
		out[i] = Choice{c.Shown, c.Rows, c.Word, c.Day, c.Blank}
	}
	return out, nil
}

// Order tells in which order a sort would put rows, and moves none: it gives their
// numbers, the one that would come first first. target and keys are those of `sheets
// sort`: "Sales", "Region", "Price:desc". It is of all rows the target has, a group of
// rows staying together with the row that sums it up; Filter.Order is of those a filter
// shows.
//
// A sort that Run refuses since moving the rows would break something (merged cells,
// a formula that reads the row above) has an order all the same.
func (w *Workbook) Order(target string, keys ...string) (rows []int, err error) {
	return w.OrderIn("", target, keys...)
}

// OrderIn is Order with texts in the order of a language, as `sheets sort --language`
// takes it: "sv", "da", "nb" or "en", with a country too ("sv-SE"). "" names none, as Order.
// Another is an error: a program that has a person's language asks Languages first.
func (w *Workbook) OrderIn(language, target string, keys ...string) (rows []int, err error) {
	defer w.caught(&err)
	q, done, err := w.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	return cli.AskOrder(q, target, language, keys)
}

// Order gives the filter's Rows as a sort by keys would put them, each for itself, and
// none where it shows none. A key is a header in the filter's Area, or a letter, as in
// Workbook.Order.
func (f *Filter) Order(keys ...string) (rows []int, err error) { return f.OrderIn("", keys...) }

// OrderIn is Order in a language, as Workbook.OrderIn.
func (f *Filter) OrderIn(language string, keys ...string) (rows []int, err error) {
	if f.of == nil {
		return nil, errors.New("only a Filter that Workbook.Filter or Filters gave has an order")
	}
	defer f.of.caught(&err)
	q, done, err := f.of.asking()
	if err != nil {
		return nil, err
	}
	defer done()
	a := f.Area
	return cli.AskOrderOf(q, a.Sheet, grid.Range{R1: a.Row1, C1: a.Col1, R2: a.Row2, C2: a.Col2}, f.Rows, language, keys)
}

// Languages are those a sort can go by, as OrderIn and `sheets sort --language` take them.
func Languages() []string { return []string{"da", "en", "nb", "sv"} }

func asked(conditions []Condition) []cli.Condition {
	out := make([]cli.Condition, len(conditions))
	for i, c := range conditions {
		out[i] = cli.Condition{Words: c.Words, Col: c.Column, Own: c.own}
	}
	return out
}

// asking is the workbook as questions are asked of it: its cells as all share them,
// or, where a formula has no result in the file, those with results worked out as
// they are needed, which is one question's at a time.
func (w *Workbook) asking() (q xlsx.Asking, done func(), err error) {
	wb, err := w.grid()
	if err != nil {
		return q, nil, err
	}
	w.values.Lock()
	if w.values.recent == nil {
		w.values.recent = &xlsx.Recent{}
	}
	q = xlsx.Asking{WB: wb, Recent: w.values.recent}
	if wb.Resolver == nil || w.state == nil {
		w.values.Unlock()
		return q, func() {}, nil
	}
	ready := false
	defer func() {
		if !ready {
			w.values.Unlock()
		}
	}()
	if q.WB, err = w.workedOut(); err != nil {
		return q, nil, err
	}
	ready = true
	return q, w.values.Unlock, nil
}

// workedOut is the workbook to work results out in; w.values is locked.
func (w *Workbook) workedOut() (*grid.Workbook, error) {
	var err error
	if w.values.worked == nil {
		w.values.worked, err = w.state.Cells()
	}
	return w.values.worked, err
}
