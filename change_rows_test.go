package sheets

import (
	"cmp"
	"fmt"
	"os"
	"slices"
	"strconv"
	"strings"
	"testing"

	"math/rand"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// What a change did, told row by row, is what going through it cell by cell tells: over
// random changes on all test workbooks, one or two at once. SEED=n for others.
func TestToldByRows(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	eachBook(t, func(t *testing.T, i int, file string) {
		w := opened(t, file)
		if w == nil {
			return
		}
		r := rand.New(rand.NewSource(seed*1000 + int64(i)))
		for range 6 {
			cmds := []Command{anEdit(r, w)}
			c, err := w.Run(cmds...)
			if err != nil {
				continue
			}
			if r.Intn(2) == 0 { // and another on what that left
				more := anEdit(r, c.After)
				if d, err := w.Run(append(cmds, more)...); err == nil {
					c, cmds = d, append(cmds, more)
				}
			}
			if !c.Changed() || c.After.kind != "xlsx" {
				continue
			}
			if a, b := fmt.Sprintf("%+v", c.Cells()), fmt.Sprintf("%+v", c.comparePlain()); a != b {
				t.Errorf("%v: cells\n%.600s\none by one\n%.600s", cmds, a, b)
			}
			if a, b := fmt.Sprint(c.Restyled()), fmt.Sprint(c.restyledPlain()); a != b {
				t.Errorf("%v: restyled\n%.600s\none by one\n%.600s", cmds, a, b)
			}
		}
	})
}

func (c *Change) restyledPlain() (areas []Area) {
	defer c.After.met(nil)
	if !c.Changed() || c.Before.state == nil || c.After.kind != "xlsx" {
		return nil
	}
	before, err := c.Before.state.Sight()
	if err != nil {
		must(err)
		return nil
	}
	after, err := c.After.state.Sight()
	if err != nil {
		must(err)
		return nil
	}
	back := c.Way.Back()
	var out []Area
	for i := range after.Sheets {
		name := after.Sheets[i].Name
		was, ok := back.To(Place{Sheet: name})
		if !ok {
			continue
		}
		used := after.Styles(name).Used()
		if !c.Way.Moves() { // cells cleared may be gone from the file
			used = used.Union(before.Styles(was.Sheet).Used())
		}
		var rows []Area
		for row := used.R1; row <= used.R2; row++ {
			from := 0
			for col := used.C1; col <= used.C2+1; col++ {
				other := false
				if col <= used.C2 {
					at, ok := Place{name, row, col}, true
					if c.Way.Moves() {
						at, ok = back.To(at)
					}
					other = ok && after.LookAt(name, row, col) != before.LookAt(cmp.Or(at.Sheet, name), at.Row, at.Col)
				}
				switch {
				case other && from == 0:
					from = col
				case !other && from > 0:
					rows = append(rows, Area{name, row, from, row, col - 1})
					from = 0
				}
			}
		}
		out = append(out, joined(rows)...)
	}
	return out
}

func (c *Change) comparePlain() []CellChange {
	before, err := c.Before.grid()
	if err != nil {
		must(err)
		return nil
	}
	after, err := c.After.grid()
	if err != nil {
		must(err)
		return nil
	}
	written, inRow := map[Place]bool{}, map[Place]bool{}
	for sheet, cells := range c.run.Wrote().Sheets() {
		for row, col := range cells.All() {
			written[Place{sheet, row, col}], inRow[Place{sheet, row, 0}] = true, true
		}
	}
	back, moves := c.Way.Back(), c.Way.Moves()
	sorted := map[string]bool{} // sheets where rows were: one that stayed is no change either
	for _, sh := range after.Sheets {
		sorted[sh.Name] = slices.ContainsFunc(c.Way.steps, func(s step) bool {
			return s.Sorted != nil && strings.EqualFold(s.Sorted.Area.Sheet, sh.Name)
		})
	}
	var out []CellChange
	look := func(sh, old *grid.Sheet, p, was Place) {
		var a, b *grid.Cell
		if sh != nil {
			a = sh.At(p.Row, p.Col)
		}
		if old != nil {
			b = old.At(was.Row, was.Col)
		}
		wrote := written[Place{strings.ToLower(p.Sheet), p.Row, p.Col}]
		if (a == nil || a.IsEmpty()) && (b == nil || b.IsEmpty()) {
			return // written or not, there was nothing and there is nothing
		}
		if a != nil && b != nil && !wrote && !a.Pending && same(a, b) {
			return
		}
		ch := CellChange{Place: p, Was: was, Written: wrote}
		if old != nil {
			ch.Before = c.Before.cellAt(before, old, was.Row, was.Col)
		}
		if sh != nil {
			ch.After = c.After.cellAt(after, sh, p.Row, p.Col)
		}
		alike := ch.Before.Kind == ch.After.Kind && ch.Before.Unknown == ch.After.Unknown && xlsx.SameResult(ch.Before.grid(), ch.After.grid())
		switch {
		case !alike || a == nil || b == nil:
		case !wrote:
			return // its formula follows what it reads
		case moves && (was != p || sorted[p.Sheet]) && followed(ch):
			return // it went with its row, or was cut and pasted
		}
		out = append(out, ch)
	}
	for _, sh := range after.Sheets {
		first := len(out)
		var old *grid.Sheet
		if at, ok := back.To(Place{Sheet: sh.Name}); ok {
			old = before.Sheet(at.Sheet)
		}
		if !moves && old != nil {
			for row := 1; row <= max(sh.Rows(), old.Rows()); row++ {
				if sh.SharesRow(old, row) && !sh.RowPending(row) && !inRow[Place{strings.ToLower(sh.Name), row, 0}] {
					continue
				}
				for col := 1; col <= max(sh.RowLen(row), old.RowLen(row)); col++ {
					p := Place{sh.Name, row, col}
					look(sh, old, p, p)
				}
			}
			continue
		}
		for row := 1; row <= sh.Rows(); row++ {
			for col := 1; col <= sh.RowLen(row); col++ {
				p := Place{sh.Name, row, col}
				was, ok := back.To(p)
				if !ok {
					look(sh, nil, p, Place{})
					continue
				}
				look(sh, before.Sheet(was.Sheet), p, was)
			}
		}
		// Those past the end of its rows now: cleared, or left behind empty.
		for _, old := range before.Sheets {
			if !moves {
				break
			}
			for row := 1; row <= old.Rows(); row++ {
				for col := 1; col <= old.RowLen(row); col++ {
					was := Place{old.Name, row, col}
					if p, ok := c.Way.To(was); ok && p.Sheet == sh.Name && p.Col > sh.RowLen(p.Row) {
						look(sh, old, p, was)
					}
				}
			}
		}
		slices.SortFunc(out[first:], func(a, b CellChange) int {
			return cmp.Or(a.Place.Row-b.Place.Row, a.Place.Col-b.Place.Col)
		})
	}
	return out
}
