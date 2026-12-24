package filter

import (
	"fmt"
	"math/rand/v2"
	"reflect"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

// What is found by an index is what looking at each cell finds: the code here does
// that, and is the plain reading of the rules.

func (b *builder) listPlainly(c *Column, vals []string) error {
	shows := func(s string) bool {
		return slices.ContainsFunc(b.cells, func(c Cell) bool { return same(c.Shown, s) })
	}
	if len(vals) == 0 {
		return fmt.Errorf("in: name the values, like in North, South")
	}
	dated := 0
	for _, x := range b.cells {
		if x.Dated {
			dated++
		}
	}
	if len(vals) == 1 && dated > 0 && !quotedText(vals[0]) {
		m := month(vals[0])
		if g := quarterA.FindStringSubmatch(vals[0]); g != nil {
			c.Dynamic = &Dynamic{Type: "Q" + g[1]}
			return nil
		} else if m > 0 && !shows(vals[0]) {
			c.Dynamic = &Dynamic{Type: "M" + strconv.Itoa(m)}
			return nil
		}
	}
	var missing []string
	for _, v := range vals {
		if strings.EqualFold(v, "blank") && !shows("blank") {
			c.Blank = true
			continue
		}
		found := false
		if g := yearAt.FindStringSubmatch(v); g != nil && dated > 0 {
			d := Dates{Unit: "year"}
			for i, p := range g[1:] {
				if p != "" {
					d.Parts[i], _ = strconv.Atoi(p)
					d.Unit = units[i]
				}
			}
			if slices.ContainsFunc(b.cells, func(x Cell) bool { return x.Dated && d.has(x.When) }) {
				c.Dates, found = append(c.Dates, d), true
			}
		}
		// What the cells that hold the number show, or that very text.
		n, _, isNum := b.numberOf(v)
		want := trimmed(unquote(v))
		var beside []string
		for _, x := range b.cells {
			if x.blank() || found && x.Dated {
				continue
			}
			if isNum && x.Kind == grid.Number && Same(x.Num, n) || same(x.Shown, want) {
				if s := trimmed(x.Shown); !slices.ContainsFunc(c.Values, func(v string) bool { return same(v, s) }) {
					c.Values = append(c.Values, s)
				}
				found = true
			}
		}
		if isNum && found {
			for _, x := range b.cells {
				if x.Kind == grid.Number && !x.Dated && !Same(x.Num, n) && slices.ContainsFunc(c.Values, func(v string) bool { return same(v, x.Shown) }) && slices.ContainsFunc(b.cells, func(y Cell) bool {
					return y.Kind == grid.Number && Same(y.Num, n) && y.Shown == x.Shown
				}) && !slices.Contains(beside, grid.ShowNumber(x.Num)) {
					beside = append(beside, grid.ShowNumber(x.Num))
				}
			}
			if len(beside) > 0 {
				b.note("Excel's list goes by what cells show: %s shows as %s too, and is let through", strings.Join(beside[:min(len(beside), 3)], ", "), v)
			}
		}
		if !found {
			missing = append(missing, v)
		}
	}
	if len(missing) == 0 {
		return nil
	}
	if len(missing) == len(vals) {
		return fmt.Errorf("no cell of the column shows %s; it shows %s", strings.Join(missing, " or "), b.sample())
	}
	b.note("no cell shows %s", strings.Join(missing, " or "))
	return nil
}

func (c *Column) showsPlainly(cells []Cell) []bool {
	out := make([]bool, len(cells))
	for i, cell := range cells {
		if cell.blank() {
			out[i] = c.Blank
			continue
		}
		out[i] = slices.ContainsFunc(c.Values, func(v string) bool { return !strings.HasPrefix(v, " ") && same(v, cell.Shown) }) ||
			cell.Dated && slices.ContainsFunc(c.Dates, func(d Dates) bool { return d.has(cell.When) })
	}
	return out
}

func TestListsAsPlainly(t *testing.T) {
	rnd := rand.New(rand.NewPCG(3, 4))
	pick := func(of []string) string { return of[rnd.IntN(len(of))] }
	words := []string{"Open", "OPEN", " open ", "co-op", "coop", "Stra\u00dfe", "STRASSE", "\u00c5r", "a\u030ar", "\u00e5r", "x\u00a02", "x 2", "x\u00b2", "TRUE", "5", "5.0", "12%", "blank", "Blank", "March", "", " ", "2026-03-05", "2026", "5.00", "#N/A", "\u5024", "a*b"}
	asked := slices.Concat(words, []string{"\"5\"", "\"2026\"", "2026-03", "2026-04", "2027", "0.12", "Q1", "Mar", "5.004", "1e3", "1,000", "4"})
	built := 0
	for range 30_000 {
		var cells []Cell
		for range rnd.IntN(12) {
			switch rnd.IntN(4) {
			case 0:
				n := []float64{5, 5.004, 5.0000000000000001, 0.12, 0, 1000, 5 + 1e-14, 5 + 1e-15}[rnd.IntN(8)]
				cells = append(cells, Cell{Kind: grid.Number, Num: n, Shown: []string{grid.ShowNumber(n), strconv.FormatFloat(n, 'f', 2, 64), ""}[rnd.IntN(3)]})
			case 1:
				when := time.Date(2026+rnd.IntN(2), time.Month(3+rnd.IntN(2)), 5+rnd.IntN(2), rnd.IntN(2), 0, 0, 0, time.UTC)
				cells = append(cells, Cell{Kind: grid.Number, Num: float64(when.Unix())/86400 + 25569, Shown: when.Format(pick([]string{"2006-01-02", "January", "2006", "Jan 2"})), Dated: true, When: when})
			case 2:
				cells = append(cells, Cell{Kind: grid.Bool, Shown: "TRUE"})
			default:
				w := pick(words)
				cells = append(cells, Cell{Kind: grid.Text, Text: w, Shown: w})
			}
		}
		var vals []string
		for range 1 + rnd.IntN(4) {
			vals = append(vals, pick(asked))
		}
		var one, two Column
		a, b := builder{cells: cells}, builder{cells: cells}
		err, plain := a.list(&one, vals), b.listPlainly(&two, vals)
		if fmt.Sprint(err) != fmt.Sprint(plain) || !reflect.DeepEqual(one, two) || !slices.Equal(a.notes, b.notes) {
			t.Fatalf("in %q over %+v:\n%+v %q %v\nplainly\n%+v %q %v", vals, cells, one, a.notes, err, two, b.notes, plain)
		}
		if err != nil {
			continue
		}
		built++
		if rnd.IntN(3) == 0 { // as files have them too
			one.Dates = append(one.Dates, Dates{Unit: pick([]string{"hour", "", "month"}), Parts: [6]int{2026, 3, 5, 1, 0, 0}})
			one.Values = append(one.Values, " open")
		}
		if one.Dynamic != nil {
			continue
		}
		if got, err := one.Shows(cells); err != nil || !slices.Equal(got, one.showsPlainly(cells)) {
			t.Fatalf("%+v over %+v shows %v (%v), plainly %v", one, cells, got, err, one.showsPlainly(cells))
		}
	}
	if built < 10_000 {
		t.Errorf("only %d lists were built", built)
	}
}

func TestInParts(t *testing.T) {
	for _, n := range []int{0, 1, partRows, partRows + 1, 5*partRows + 7} {
		met := make([]int, n)
		err := inParts(n, func(from, to int) error {
			for i := from; i < to; i++ {
				met[i]++
			}
			if from >= partRows {
				return fmt.Errorf("at %d", from)
			}
			return nil
		})
		if slices.ContainsFunc(met, func(k int) bool { return k != 1 }) || (err != nil) != (n > partRows) || err != nil && err.Error() != fmt.Sprintf("at %d", partRows) {
			t.Errorf("%d: %v", n, err)
		}
	}
}
