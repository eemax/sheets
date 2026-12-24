package sheets

import (
	"fmt"
	"math/rand"
	"path/filepath"
	"strings"
	"sync"
	"testing"
)

// atOnceBooks are books that hold, between them, names, tables, conditional formats, results
// missing and stale, drawings, and LAMBDAs, groups and patterns.
var atOnceBooks = []string{"review-names.xlsx", "march_floor.xlsx", "noresults.xlsx", "paint_openpyxl.xlsx", "newer.xlsx"}

// atOnceEdits lead from a book as opened to versions that share what is known of
// it: a typed cell, a formula by a name, rows moved, a format.
func atOnceEdits(sheet string) []Command {
	p := func(row, col int) string { return Place{sheet, row, col}.String() }
	return []Command{
		Cmd("name", Area{sheet, 2, 2, 9, 2}.String(), "HeldCells"),
		Cmd("set", p(40, 9), "=SUM(HeldCells)+1"),
		Cmd("cond", Area{sheet, 2, 1, 9, 4}.String(), ">3", "fill=yellow"),
	}
}

// somethingAtOnce is what one goroutine does with a version, and all it finds.
func somethingAtOnce(w *Workbook, before []byte, seed int64) string {
	r := rand.New(rand.NewSource(seed))
	var out strings.Builder
	say := func(c *Change, err error) *Change {
		if err != nil || c == nil {
			fmt.Fprintln(&out, err)
			return nil
		}
		for _, s := range c.Said {
			fmt.Fprintln(&out, s.Text, s.Problems, s.Fixes)
			for _, name := range []string{"out.png", "out.csv"} {
				fmt.Fprintf(&out, "%x\n", s.Files[name])
			}
		}
		return c
	}
	sheet := w.Sheets()[0]
	h := NewHistory(w)
	for n := range 4 {
		now := h.Now()
		switch (int(seed) + n) % 6 {
		case 0: // read, and drawn
			say(now.Run(Cmd("render", sheet, "-o", "out.png")))
			if v, err := now.View(sheet); err == nil {
				for p, s := range v.Seen(Area{sheet, 1, 1, 12, 9}) {
					fmt.Fprint(&out, p, s.Fill, s.By)
				}
			}
		case 1: // checked, with an hour or none to work results out in
			say(now.Run(Cmd("check")))
			say(now.Run(Command{Words: []string{"check", "--against", "was.xlsx"}, Files: map[string][]byte{"was.xlsx": before}}))
		case 2: // what reads what
			for row := 1; row < 8; row++ {
				areas, all := now.Reads(Place{sheet, row, 3})
				readers, maybe := now.ReadBy(Place{sheet, row, 2})
				fmt.Fprintln(&out, areas, all, readers, maybe)
			}
		case 3: // its file, and one made of it
			now.Bytes()
			say(now.Run(Cmd("convert", "out.csv")))
		}
		var cmd Command
		if cell, v := something(r, now); r.Intn(3) > 0 && v != "" {
			cmd = Cmd("set", cell, v)
		} else if cmd = anEdit(r, now); r.Intn(2) == 0 {
			cmd = Cmd("set", Place{sheet, 3 + n, 8}.String(), "=SUBTOTAL(109,HeldCells)*2")
		}
		c := say(now.Run(cmd))
		if c == nil {
			continue
		}
		fmt.Fprintln(&out, c.Cells(), c.Way.Steps(), c.Report())
		if next, err := h.Then(c); err == nil {
			h = next
		}
	}
	if len(h.Changes()) > 1 {
		if out2, err := h.Without(0); err != nil {
			fmt.Fprintln(&out, err)
		} else {
			fmt.Fprintln(&out, all(out2.Now()))
		}
	}
	fmt.Fprintln(&out, all(h.Now()))
	return out.String()
}

// Two books held in one program, versions of one, one read while another is
// saved: they share what is known of them, and never what is written. Each finds
// what it finds alone, and go test -race that nothing is written unguarded.
func TestAtOnce(t *testing.T) {
	const each = 2
	type held struct {
		name   string
		w      *Workbook
		before []byte
	}
	versions := func() (out []held) {
		for _, name := range atOnceBooks {
			w := opened(t, filepath.Join("internal/xlsx/testdata", name))
			before, err := w.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			out = append(out, held{name, w, before})
			for i, cmd := range atOnceEdits(w.Sheets()[0]) {
				c, err := w.Run(cmd)
				if err != nil {
					t.Fatalf("%s: %v: %v", name, cmd.Words, err)
				}
				w = c.After
				out = append(out, held{fmt.Sprint(name, " after ", i+1), w, before})
			}
		}
		return out
	}
	alone, together := versions(), versions()
	want := make([][each]string, len(alone))
	for i, v := range alone {
		for n := range each {
			want[i][n] = somethingAtOnce(v.w, v.before, int64(i*each+n))
		}
	}
	var wg sync.WaitGroup
	for i, v := range together {
		for n := range each {
			wg.Go(func() {
				if got := somethingAtOnce(v.w, v.before, int64(i*each+n)); got != want[i][n] {
					a, b := firstApart(got, want[i][n])
					t.Errorf("%s, %d: at once with others it finds\n%s\nalone\n%s", v.name, n, a, b)
				}
			})
		}
	}
	wg.Wait()
}

// firstApart is the first line in which two texts differ, from a little before
// where they do.
func firstApart(a, b string) (string, string) {
	as, bs := strings.Split(a, "\n"), strings.Split(b, "\n")
	for i := range min(len(as), len(bs)) {
		if x, y := as[i], bs[i]; x != y {
			at := 0
			for at < min(len(x), len(y)) && x[at] == y[at] {
				at++
			}
			from := max(at-200, 0)
			return fmt.Sprintf("line %d, from %d: %.600s", i+1, from, x[from:]), fmt.Sprintf("line %d, from %d: %.600s", i+1, from, y[from:])
		}
	}
	return fmt.Sprintf("%d lines", len(as)), fmt.Sprintf("%d lines", len(bs))
}

// What is known of a workbook's formulas goes from version to version as it is.
// Several goroutines type into one version whose knowledge came so, and what two
// versions have from one before them is made ready for both at once.
func TestSharedAtOnce(t *testing.T) {
	first := opened(t, "internal/xlsx/testdata/aud_tot.xlsx")
	first.Ready()
	sheet := first.Sheets()[0]
	ran := func(w *Workbook, words ...string) *Workbook {
		c, err := w.Run(Cmd(words...))
		if err != nil {
			t.Errorf("%v: %v", words, err)
			return w
		}
		return c.After
	}
	atOnce := func(n int, fn func(i int)) {
		var wg sync.WaitGroup
		start := make(chan struct{})
		for i := range n {
			wg.Go(func() {
				<-start
				fn(i)
			})
		}
		close(start)
		wg.Wait()
	}
	area := Area{sheet, 2, 1, 9, 4}.String()
	p := func(row, col int) string { return Place{sheet, row, col}.String() }
	for round := range 12 {
		base := ran(first, "cond", area, ">"+fmt.Sprint(round), "fill=yellow")
		var next [3]*Workbook
		atOnce(len(next), func(i int) {
			next[i] = ran(base, "cond", area, "<"+fmt.Sprint(i), "fill=red")
			next[i].Ready()
		})
		atOnce(8, func(i int) {
			w := next[i%2]
			if i > 5 {
				w.Reads(Place{sheet, 2, 2})
				w.ReadBy(Place{sheet, 2, 2})
			}
			got := ran(w, "set", p(30, 5+i), "=1+"+fmt.Sprint(i)).Cell(Place{sheet, 30, 5 + i})
			if got.String() != fmt.Sprint(1+i) {
				t.Errorf("typed =1+%d beside others: %+v", i, got)
			}
		})
	}
}
