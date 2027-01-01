package cli

import (
	"errors"
	"fmt"
	"slices"
	"weak"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// Questions of a held workbook that change nothing. Their words are those of the
// commands filter and sort, read by the same functions.

// Condition is one of a filter: in the words the filter command takes, or, where it
// has none, the choice as the file has it.
type Condition struct {
	Col    int // the sheet's
	Header string
	Words  string
	Says   string // for people, and always there
	Own    *filter.Column
}

// firstWhere is a target, the first sheet where none is given.
func firstWhere(q xlsx.Asking, target string) string {
	if s := q.WB.FirstVisible(); target == "" && s != nil {
		return grid.QuoteSheet(s.Name)
	}
	return target
}

type filterAim struct {
	sheet string
	o     book.FilterOptions
	at    grid.Range
}

// aim finds what a filter is to be on, once per version and target.
func aim(q xlsx.Asking, target string) (filterAim, error) {
	target = firstWhere(q, target)
	is, err := q.Of(weak.Make(q.WB), "filter "+target, func() (any, int, error) {
		sheet, o, err := filterTarget(q.WB, target)
		if err != nil {
			return nil, 0, err
		}
		return filterAim{sheet, o, filterOver(q.WB, q.WB.Sheet(sheet), o)}, 1, nil
	})
	if err != nil {
		return filterAim{}, err
	}
	return is.(filterAim), nil
}

func asked(q xlsx.Asking, target string, conds []Condition) (filterAim, error) {
	to, err := aim(q, target)
	if err != nil {
		return to, err
	}
	s := q.WB.Sheet(to.sheet)
	to.o.Set = nil
	for _, c := range conds {
		set := book.FilterChoice{Col: c.Col, Is: c.Own}
		if c.Words != "" {
			col, cond, err := filterWords(q.WB, s, to.at, c.Words)
			if err != nil {
				return to, err
			}
			set = book.FilterChoice{Col: col, Cond: cond}
		} else if c.Own == nil {
			return to, errors.New(`a condition needs its words, like "Units > 100"`)
		}
		to.o.Set = append(to.o.Set, set)
	}
	return to, nil
}

// AskFilter tells which rows a filter would show.
func AskFilter(q xlsx.Asking, target string, conds []Condition) (sheet string, a xlsx.FilterAnswer, err error) {
	to, err := asked(q, target, conds)
	if err != nil {
		return "", a, err
	}
	a, err = q.Filter(to.sheet, to.o)
	return to.sheet, a, err
}

// AskChoices tells what the button of a column offers under conditions on others.
func AskChoices(q xlsx.Asking, target, column, lang string, conds []Condition) ([]filter.Choice, error) {
	lang, err := xlsx.SortLanguage(lang)
	if err != nil {
		return nil, err
	}
	to, err := asked(q, target, conds)
	if err != nil {
		return nil, err
	}
	col, more, err := filterWords(q.WB, q.WB.Sheet(to.sheet), to.at, column)
	if err != nil {
		return nil, err
	}
	if more != "" {
		return nil, fmt.Errorf("%q: name the column alone", column)
	}
	return q.Choices(to.sheet, to.o, col, lang)
}

var errNoKeys = errors.New("name the columns to order by, like Price:desc")

// AskOrderOf tells it for some rows under the header row of at.
func AskOrderOf(q xlsx.Asking, sheet string, at grid.Range, rows []int, lang string, words []string) ([]int, error) {
	s := q.WB.Sheet(sheet)
	if s == nil {
		return nil, fmt.Errorf("no sheet %q", sheet)
	}
	if len(words) == 0 {
		return nil, errNoKeys
	}
	r := at
	r.R1++
	keys, err := sortKeys(q.WB, s, r, at.R1, lang, words)
	if err != nil {
		return nil, err
	}
	return q.OrderOf(s.Name, r, rows, plainKeys(keys))
}

// AskOrder tells the order a sort would give.
func AskOrder(q xlsx.Asking, target, lang string, words []string) ([]int, error) {
	if len(words) == 0 {
		return nil, errNoKeys
	}
	type sortAim struct {
		sheet  string
		r      grid.Range
		header int
	}
	target = firstWhere(q, target)
	is, err := q.Of(weak.Make(q.WB), "sort "+target, func() (any, int, error) {
		sheet, r, header, err := sortTarget(q.WB, target)
		return sortAim{sheet, r, header}, 1, err
	})
	if err != nil {
		return nil, err
	}
	to := is.(sortAim)
	keys, err := sortKeys(q.WB, q.WB.Sheet(to.sheet), to.r, to.header, lang, words)
	if err != nil {
		return nil, err
	}
	return q.Order(to.sheet, to.r, plainKeys(keys))
}

// Conditions are what is chosen in a filter a file has, each in words that, read
// again, let the very same rows through; without Words where none do.
func Conditions(q xlsx.Asking, sheet string, on filter.On) []Condition {
	var out []Condition
	s := q.WB.Sheet(sheet)
	labels := filter.Labels(q.WB, s, on.Ref)
	for i := range on.Columns {
		c := &on.Columns[i]
		if !c.Active() || c.ID >= on.Ref.Cols() {
			continue
		}
		col := on.Ref.C1 + c.ID
		label := filter.Label(q.WB, s, on.Ref.R1, col)
		x := Condition{Col: col, Header: label, Says: labels[c.ID] + " " + on.ColumnWords(*c), Own: c}
		if cond, ok := q.Say(s, on, c); ok {
			for _, name := range []string{labels[c.ID], "[" + label + "]", grid.ColName(col)} {
				if at, is, err := filterWords(q.WB, s, on.Ref, name+" "+cond); err == nil && at == col && is == cond {
					x.Words = name + " " + cond
					break
				}
			}
		}
		out = append(out, x)
	}
	return slices.Clip(out)
}
