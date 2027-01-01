package xlsx

import (
	"errors"
	"fmt"
	"slices"
	"strings"
	"sync"
	"weak"

	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
)

// Questions of a workbook that change nothing: which rows a filter would show, what
// a column's button offers, what order a sort would give. They are worked out by
// filtering.plan and sorting.values, as the edits are.

// Asking is a workbook asked, and what is kept of the questions before.
type Asking struct {
	WB     *grid.Workbook
	Recent *Recent
}

// Recent keeps what was last worked out of columns, for the next question about them.
// Versions of a workbook share one: it holds a few columns whatever their number.
type Recent struct {
	mu   sync.Mutex
	list []keptAnswer // the last used last
}

type keptAnswer struct {
	of   any // a weak pointer to the sheet, or workbook, it is of
	what any
	size int
	is   any
}

// keptSize is how many cells may be kept, about 80 bytes each: three columns of a
// sheet of 100,000 rows. The last one stays whatever its size.
const keptSize = 1 << 18

// Of gives what make worked out before of the same thing, or has it work now. of is
// weak: a version let go goes.
func (k *Recent) Of(of, what any, make func() (is any, size int, err error)) (any, error) {
	k.mu.Lock()
	i := slices.IndexFunc(k.list, func(a keptAnswer) bool { return a.of == of && a.what == what })
	if i >= 0 {
		a := k.list[i]
		k.list = append(slices.Delete(k.list, i, i+1), a)
		k.mu.Unlock()
		return a.is, nil
	}
	k.mu.Unlock()
	is, size, err := make()
	if err != nil {
		return nil, err
	}
	k.mu.Lock()
	defer k.mu.Unlock()
	k.list = append(k.list, keptAnswer{of, what, size, is})
	all := 0
	for i, a := range slices.Backward(k.list) {
		if all += a.size; all > keptSize && i < len(k.list)-1 {
			k.list = slices.Delete(k.list, 0, i+1)
			break
		}
	}
	return is, nil
}

// Of is Recent.Of, where nothing is kept of what lacks a result for want of time: who
// asks next may have it.
func (q Asking) Of(of, what any, make func() (is any, size int, err error)) (any, error) {
	var cut any
	is, err := q.Recent.Of(of, what, func() (any, int, error) {
		before := cuts(q.WB)
		is, size, err := make()
		if err == nil && cuts(q.WB) > before {
			cut, err = is, grid.ErrLater
		}
		return is, size, err
	})
	if cut != nil {
		return cut, nil
	}
	return is, err
}

type (
	cellsKept struct {
		rows grid.Range
		col  int
	}
	orderKept struct {
		rows grid.Range
		col  int
		lang string
	}
)

func (q Asking) cells(s *grid.Sheet, rows grid.Range, col int) ([]filter.Cell, error) {
	rows.C1, rows.C2 = col, col
	is, err := q.Of(weak.Make(s), cellsKept{rows, col}, func() (any, int, error) {
		c, err := filter.Cells(q.WB, s, rows, col, nil)
		return c, len(c), err
	})
	if err != nil {
		return nil, err
	}
	return is.([]filter.Cell), nil
}

// filtering is Editor.Filter's, for a question.
func (q Asking) filtering(s *grid.Sheet) *filtering {
	g := &filtering{wb: q.WB, s: s, cells: func(rows grid.Range, col int) ([]filter.Cell, error) { return q.cells(s, rows, col) }}
	for _, t := range s.Tables {
		g.tables = append(g.tables, tableNow{name: t.Name, sheet: s.Name, ref: t.Range, headers: map[bool]int{false: 1}[t.Headless], totals: t.Totals})
	}
	g.table = func(name string) (tableNow, error) {
		for _, t := range g.tables {
			if strings.EqualFold(t.name, name) {
				return t, nil
			}
		}
		return tableNow{}, fmt.Errorf("no Excel table %q on sheet %s", name, grid.QuoteSheet(s.Name))
	}
	return g
}

// planned works out a filter as Editor.Filter does, for a question: over whatever
// range is asked about, and to have the conditions asked alone.
func (q Asking) planned(sheet string, o FilterOptions) (*filterPlan, error) {
	g := q.filtering(q.WB.Sheet(sheet))
	o.Alone, o.asked = true, true
	return g.plan(o)
}

// FilterAnswer is what a filter would do.
type FilterAnswer struct {
	On    filter.On
	Rows  []int // those it shows
	Notes []string
}

// Filter tells what Editor.Filter would, with the conditions given alone.
func (q Asking) Filter(sheet string, o FilterOptions) (FilterAnswer, error) {
	p, err := q.planned(sheet, o)
	if err != nil {
		return FilterAnswer{}, err
	}
	a := FilterAnswer{On: filter.Over(q.WB, q.WB.Sheet(sheet), o.Table, p.want), Notes: p.notes}
	s := q.WB.Sheet(sheet)
	for i, yes := range p.show[:p.want.Rows().Rows()] {
		if yes && !s.RowFlat(p.first+i) {
			a.Rows = append(a.Rows, p.first+i)
		}
	}
	return a, nil
}

// Choices are the lines the button of a column offers, under conditions on others,
// in the order a sort in that language gives them.
func (q Asking) Choices(sheet string, o FilterOptions, col int, lang string) ([]filter.Choice, error) {
	o.Set = slices.DeleteFunc(slices.Clone(o.Set), func(c FilterChoice) bool { return c.Col == col })
	p, err := q.planned(sheet, o)
	if err != nil {
		return nil, err
	}
	s, rows := q.WB.Sheet(sheet), p.want.Rows()
	cells, err := q.cells(s, rows, col)
	if err != nil {
		return nil, err
	}
	show := p.show[:rows.Rows()]
	if len(s.FlatRows) > 0 {
		for i := range show {
			show[i] = show[i] && !s.RowFlat(rows.R1+i)
		}
	} else if !p.want.Active() {
		show = nil
	}
	list := filter.Choices(cells, show, q.WB.Date1904)
	vals, of := make([]sortValue, len(list)), newSortValues(lang)
	units := rowUnits(len(list))
	for i, c := range list {
		vals[i] = of.of(s.At(rows.R1+c.Cell, col))
		if c.Blank {
			vals[i] = of.of(nil)
		}
	}
	sortBy(units, []SortKey{{Col: col, Language: lang}}, [][]sortValue{vals})
	out := make([]filter.Choice, len(list))
	for i, u := range units {
		out[i] = list[u.key]
	}
	return out, nil
}

// errSome says that some rows' values are known, and not all: nothing to keep.
var errSome = errors.New("some rows alone")

// Order gives the rows of r in the order a sort by keys would put them, moving none,
// each group with the row that sums it up.
func (q Asking) Order(sheet string, r grid.Range, keys []SortKey) ([]int, error) {
	s := q.WB.Sheet(sheet)
	units, _, err := groupUnits(sheet, r, func(i int) int { return s.Outline.LevelOf(false, r.R1+i) }, s.Outline.Above)
	if err != nil {
		return nil, err
	}
	return q.order(s, r, units, nil, keys)
}

// OrderOf gives rows of r in that order, each for itself.
func (q Asking) OrderOf(sheet string, r grid.Range, rows []int, keys []SortKey) ([]int, error) {
	units := make([]sortUnit, 0, len(rows))
	met := make([]bool, r.Rows())
	for _, row := range rows {
		i := row - r.R1
		if i < 0 || i >= len(met) {
			return nil, fmt.Errorf("row %d is outside %s", row, grid.FormatRef(sheet, r))
		}
		if met[i] {
			return nil, fmt.Errorf("row %d is given twice", row)
		}
		met[i] = true
		units = append(units, sortUnit{i, i, i})
	}
	if len(rows) == 0 { // whatever the cells hold
		return []int{}, nil
	}
	return q.order(q.WB.Sheet(sheet), r, units, rows, keys)
}

// order puts units of r in order; only are the rows they are of, where not all.
func (q Asking) order(s *grid.Sheet, r grid.Range, units []sortUnit, only []int, keys []SortKey) ([]int, error) {
	g := &sorting{wb: q.WB, s: s, r: r, value: func(int, int) (grid.Cell, bool, error) { return grid.Cell{}, false, nil }}
	vals := make([][]sortValue, len(keys))
	for i, k := range keys {
		of := orderKept{r, k.Col, k.Language}
		of.rows.C1, of.rows.C2 = 1, 1
		is, err := q.Of(weak.Make(s), of, func() (any, int, error) {
			g := *g
			g.keys = []SortKey{k}
			v, err := g.values()
			if err != nil && len(only) > 0 { // what others show does not matter
				g.only = only
				var some [][]sortValue
				if some, err = g.values(); err == nil {
					vals[i] = some[0]
					err = errSome
				}
			}
			if err != nil {
				return nil, 0, err
			}
			return v[0], len(v[0]) / 2, nil
		})
		switch {
		case vals[i] != nil:
		case err != nil:
			return nil, err
		default:
			vals[i] = is.([]sortValue)
		}
	}
	sortBy(units, keys, vals)
	out := make([]int, 0, len(units))
	for _, u := range units {
		for i := u.from; i <= u.to; i++ {
			out = append(out, r.R1+i)
		}
	}
	return out, nil
}

// Say gives a column's choice in a filter as a condition in words, where what is built
// of them lets the same cells through, those of rows written below the filter since
// among them: asking takes them in.
func (q Asking) Say(s *grid.Sheet, on filter.On, c *filter.Column) (string, bool) {
	over := filter.Filter{Ref: on.Ref}
	if on.Table == "" {
		q.filtering(s).takeBelow(&over.Ref)
	}
	cells, err := q.cells(s, over.Rows(), on.Ref.C1+c.ID)
	if err != nil {
		return "", false
	}
	is, err := c.Shows(cells)
	if err != nil {
		return "", false
	}
	for _, words := range on.Conditions(*c) {
		back, _, err := filter.Build(c.ID, words, cells, q.WB.Date1904)
		if err != nil {
			continue
		}
		if again, err := back.Shows(cells); err == nil && slices.Equal(is, again) {
			return words, true
		}
	}
	return "", false
}
