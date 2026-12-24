package filter

import (
	"runtime"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
)

// partRows is how many cells one goroutine looks at in one go: fewer are done
// where they are asked for.
const partRows = 4096

// inParts calls fn for parts of 0..n, side by side where there are many. Of their
// errors it gives that of the first part.
func inParts(n int, fn func(from, to int) error) error {
	if n <= partRows {
		return fn(0, n)
	}
	errs := make([]error, (n+partRows-1)/partRows)
	next := make(chan int, len(errs))
	for i := range errs {
		next <- i
	}
	close(next)
	var wg fault.Group
	for range min(len(errs), runtime.GOMAXPROCS(0)) {
		wg.Go("values of a filter", func() {
			for i := range next {
				errs[i] = fn(i*partRows, min(n, (i+1)*partRows))
			}
		})
	}
	wg.Wait()
	for _, err := range errs {
		if err != nil {
			return err
		}
	}
	return nil
}

// A textIndex finds, among many texts, those that same takes for one with another,
// without comparing it with each. Each has a number of the caller's.
type textIndex map[string][]numbered

type numbered struct {
	text string
	n    int
}

// textKey is one for texts that are the same, and now and then for others.
func textKey(s string) string { return engine.TextKey(strings.ReplaceAll(trimmed(s), "\u00a0", " ")) }

func (t *textIndex) add(s string, n int) { t.file(textKey(s), s, n) }

func (t *textIndex) file(key, s string, n int) {
	if *t == nil {
		*t = textIndex{}
	}
	(*t)[key] = append((*t)[key], numbered{s, n})
}

// like gives the numbers of the texts that are the same as s, in the order they were
// added.
func (t textIndex) like(s string) (out []int) {
	if len(t) == 0 {
		return nil
	}
	for _, x := range t[textKey(s)] {
		if same(x.text, s) {
			out = append(out, x.n)
		}
	}
	return out
}

func (t textIndex) has(s string) bool {
	return len(t) > 0 && slices.ContainsFunc(t[textKey(s)], func(x numbered) bool { return same(x.text, s) })
}

// dateIndex finds whether a day is in one of many Dates.
type dateIndex struct {
	in    map[Dates]bool
	units []string // of those in it
	odd   []Dates  // of no unit there is
}

func (x *dateIndex) add(d Dates) {
	i := slices.Index(units, d.Unit)
	if i < 0 {
		x.odd = append(x.odd, d)
		return
	}
	clear(d.Parts[i+1:]) // which do not count
	if x.in == nil {
		x.in = map[Dates]bool{}
	}
	x.in[d] = true
	if !slices.Contains(x.units, d.Unit) {
		x.units = append(x.units, d.Unit)
	}
}

func (x *dateIndex) has(t time.Time) bool {
	for _, u := range x.units {
		if x.in[datesOf(t, u)] {
			return true
		}
	}
	return slices.ContainsFunc(x.odd, func(d Dates) bool { return d.has(t) })
}

// datesOf is the year, the month, … a time is in.
func datesOf(t time.Time, unit string) Dates {
	d := Dates{Unit: unit, Parts: [6]int{t.Year(), int(t.Month()), t.Day(), t.Hour(), t.Minute(), t.Second()}}
	clear(d.Parts[slices.Index(units, unit)+1:])
	return d
}

// kinds are a column's cells that are not blank, one of each kind (alike in number
// and in what they show), in order, with what finds those of a value: a list of a
// thousand values is not looked for cell by cell.
type kinds struct {
	cells []Cell
	shown textIndex
	nums  map[string][]int
	dates map[Dates]bool // the years, months and days there are
}

func kindsOf(cells []Cell) *kinds {
	type kind struct {
		kind  grid.Kind
		num   float64
		shown string
		dated bool
	}
	k := &kinds{nums: map[string][]int{}, dates: map[Dates]bool{}}
	met := map[kind]bool{}
	for _, c := range cells {
		if is := (kind{c.Kind, c.Num, c.Shown, c.Dated}); !c.blank() && !met[is] {
			met[is] = true
			k.cells = append(k.cells, c)
		}
	}
	keys, nums := make([]string, len(k.cells)), make([]string, len(k.cells))
	_ = inParts(len(k.cells), func(from, to int) error {
		for i := from; i < to; i++ {
			if keys[i] = textKey(k.cells[i].Shown); k.cells[i].Kind == grid.Number {
				nums[i] = digits(k.cells[i].Num)
			}
		}
		return nil
	})
	for i, c := range k.cells {
		k.shown.file(keys[i], c.Shown, i)
		if c.Kind == grid.Number {
			k.nums[nums[i]] = append(k.nums[nums[i]], i)
		}
		if c.Dated {
			for _, u := range units[:3] {
				k.dates[datesOf(c.When, u)] = true
			}
		}
	}
	return k
}

// digits is alike for the numbers Same takes for one.
func digits(v float64) string {
	if v == 0 {
		return "0" // and -0
	}
	return strconv.FormatFloat(v, 'e', 14, 64)
}
