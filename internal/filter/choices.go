package filter

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A Choice is a line of the list a column's button offers.
type Choice struct {
	Shown string // what the cells show; of a day 2026-03-05
	Rows  int    // how many
	// Word is the value in a condition's list (State in Open, "a, b") that is this
	// line and no other; "" where there is none.
	Word       string
	Day, Blank bool
	Cell       int // the first of its cells
}

// Choices are the lines of the list over cells, of those show lets through (nil for
// all): one for all that a list takes for one text, one for a day, one for blank.
func Choices(cells []Cell, show []bool, d1904 bool) []Choice {
	const blank = -1
	line := make([]int, len(cells)) // of each cell
	far := map[int]bool{}           // days after 9999, which no list says
	var all []Choice
	texts, days, exact := textIndex{}, map[Dates]int{}, map[string]int{}
	other := map[string]bool{} // what cells that hold a day show
	nums := map[string]int{}   // the line of the cells that hold a number, blank for several
	keys := make([]string, len(cells))
	hold := make([]string, len(cells))
	_ = inParts(len(cells), func(from, to int) error {
		for i := from; i < to; i++ {
			c := &cells[i]
			if c.blank() {
				continue
			}
			if keys[i] = textKey(c.Shown); c.Kind == grid.Number {
				hold[i] = digits(c.Num)
			}
		}
		return nil
	})
	blanks := Choice{Blank: true, Word: "blank"}
	for i := range cells {
		c := &cells[i]
		in, met := blank, true
		switch {
		case c.blank():
		case c.Dated:
			d := datesOf(c.When, "day")
			if in, met = days[d]; !met {
				in = len(all)
				days[d], far[in] = in, d.Parts[0] > 9999 || d.Parts[0] < 1
				all = append(all, Choice{Shown: fmt.Sprintf("%04d-%02d-%02d", d.Parts[0], d.Parts[1], d.Parts[2]), Day: true, Cell: i})
			}
			other[keys[i]] = true
		default:
			if in, met = exact[c.Shown]; met {
				break
			}
			if at := slices.IndexFunc(texts[keys[i]], func(x numbered) bool { return same(x.text, c.Shown) }); at >= 0 {
				in = texts[keys[i]][at].n
			} else {
				in = len(all)
				texts.file(keys[i], c.Shown, in)
				all = append(all, Choice{Shown: trimmed(c.Shown), Cell: i})
			}
			exact[c.Shown] = in
		}
		line[i] = in
		if hold[i] != "" {
			if was, met := nums[hold[i]]; met && was != in {
				in = blank
			}
			nums[hold[i]] = in
		}
	}
	for i, in := range line {
		if show != nil && !show[i] {
			continue
		}
		if in == blank {
			blanks.Rows++
		} else {
			all[in].Rows++
		}
	}
	b := builder{d1904: d1904}
	_ = inParts(len(all), func(from, to int) error {
		for i := from; i < to; i++ {
			c := &all[i]
			n, _, isNum := b.numberOf(c.Shown)
			at, held := nums[digits(n)]
			alone := !isNum || !held || at == i // as a number, it is of this line's cells alone
			if c.Day {
				if alone && !texts.has(c.Shown) && !far[i] {
					c.Word = c.Shown
				}
				continue
			}
			if other[textKey(c.Shown)] {
				continue // a day may show as this
			}
			_, dated := datesIn(c.Shown)
			if alone && !strings.ContainsAny(c.Shown, "\",") && strings.TrimSpace(c.Shown) == c.Shown &&
				!(dated && len(days) > 0) && month(c.Shown) == 0 && !quarterA.MatchString(c.Shown) && !strings.EqualFold(c.Shown, "blank") {
				c.Word = c.Shown
			} else {
				c.Word = `"` + strings.ReplaceAll(c.Shown, `"`, `""`) + `"`
			}
		}
		return nil
	})
	if texts.has("blank") || other[textKey("blank")] {
		blanks.Word = ""
	}
	all = append(all, blanks)
	return slices.DeleteFunc(all, func(c Choice) bool { return c.Rows == 0 })
}
