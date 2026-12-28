package sheets

import (
	"cmp"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// stock is a workbook to bring a sheet from.
var stock = sync.OnceValue(func() []byte {
	b, err := os.ReadFile("internal/xlsx/testdata/bring/stock_xlsxwriter.xlsx")
	if err != nil {
		panic(err)
	}
	return b
})

// anEdit is any of the commands that change a workbook, near what is there.
func anEdit(r *rand.Rand, w *Workbook) Command {
	names := w.Sheets()
	sheet := names[r.Intn(len(names))]
	u := w.Used(sheet)
	row, col := func() int { return 1 + r.Intn(u.Row2+2) }, func() int { return 1 + r.Intn(u.Col2+2) }
	cell := func() string { return Place{sheet, row(), col()}.String() }
	block := func() string {
		a := Area{Sheet: sheet, Row1: row(), Col1: col()}
		a.Row2, a.Col2 = a.Row1+r.Intn(4), a.Col1+r.Intn(3)
		return a.String()
	}
	lines := func(n int) string { return strconv.Itoa(n) + ":" + strconv.Itoa(n+r.Intn(3)) }
	letters := func(n int) string {
		s := Place{"S", 0, n}.String()
		return s[strings.Index(s, "!")+1:]
	}
	q := Place{Sheet: sheet}.String()
	// filled is a range, and a formula for its first cell that reads the cells
	// around it: in its row, a few rows away, at a fixed place, in a range.
	filled := func() (string, string) {
		a := Area{Sheet: sheet, Row1: row(), Col1: col()}
		a.Row2, a.Col2 = a.Row1+r.Intn(6), a.Col1+max(0, r.Intn(5)-2)
		end := func(at Place) string {
			at.Row, at.Col = max(1, at.Row), max(1, at.Col)
			s := at.String()
			s = s[strings.LastIndex(s, "!")+1:]
			i := strings.IndexAny(s, "0123456789")
			return []string{s, s, s, s[:i] + "$" + s[i:], "$" + s, "$" + s[:i] + "$" + s[i:]}[r.Intn(6)]
		}
		near := func() Place {
			return Place{sheet, a.Row1 + []int{0, 0, 0, 0, -1, 1, 2, -3}[r.Intn(8)], col()}
		}
		one := near()
		f := "=N(" + end(one) + ")+1"
		switch r.Intn(5) {
		case 0:
			f = "=N(" + end(one) + ")*N(" + end(near()) + ")"
		case 1:
			f = "=SUM(" + end(one) + ":" + end(Place{sheet, one.Row + r.Intn(4), one.Col + r.Intn(2)}) + ")"
		case 2:
			f = "=N(" + end(one) + ")-N(" + Place{names[0], row(), 1}.String() + ")"
		}
		return a.String(), f
	}
	switch r.Intn(36) {
	case 30, 31: // one more condition, or a filter where there was none
		top := min(row(), u.Row2)
		a := Area{sheet, max(1, top), 1, max(1, u.Row2), max(1, u.Col2)}
		return Cmd("filter", []string{q, a.String()}[r.Intn(2)], letters(1+r.Intn(max(1, u.Col2)))+[]string{" > 2", " not blank", " <> x", " top 3", " contains a", " blank"}[r.Intn(6)])
	case 32:
		return Cmd("filter", q, []string{"--clear", "--reapply", "--off"}[r.Intn(3)])
	case 33:
		return Cmd("fill", block())
	case 34:
		a := Area{Sheet: sheet, Row1: row(), Col1: col()}
		a.Row2, a.Col2 = a.Row1, a.Col1
		if r.Intn(3) == 0 {
			a.Col2 += 1 + r.Intn(3)
		} else {
			a.Row2 += 1 + r.Intn(5)
		}
		c := Cmd("fill", a.String(), []string{"Jan", "1", "2026-01-31", "Week 1"}[r.Intn(4)])
		if r.Intn(2) == 0 {
			_, f := filled()
			c.Words[2] = f
		}
		return c
	case 35:
		return Cmd("fill", cell(), []string{"1", "2026-01-31", "Mon"}[r.Intn(3)], "--count", strconv.Itoa(2+r.Intn(6)), []string{"--right", "--right=false"}[r.Intn(2)])
	case 22, 23, 24:
		a, f := filled()
		return Cmd("set", a, f)
	case 28:
		return Command{Words: []string{"write", q, "--append"}, Input: "a\t1\nb\t2\n"}
	case 29:
		return Cmd("query", "select 7 as n, 'x' as s union all select 8, 'y'", "--into", q+"!"+letters(u.Col2+2)+strconv.Itoa(row()))
	case 25:
		a, f := filled()
		return Cmd("cond", a, []string{f + ">2", "> " + f, "between " + f + " and " + f + "+9"}[r.Intn(3)], "fill=red")
	case 26:
		a, f := filled()
		return Cmd("validate", a, "formula", f+">2")
	case 27:
		a, _ := filled()
		return Cmd("copy", cell(), a)
	case 0, 1:
		return Cmd("rows", "insert", q+"!"+lines(row()))
	case 2:
		return Cmd("rows", "delete", q+"!"+lines(row()))
	case 3:
		return Cmd("cols", "insert", q+"!"+letters(col()))
	case 4:
		return Cmd("cols", "delete", q+"!"+letters(col()))
	case 5, 6, 7:
		if u.Row2 < 2 {
			return Cmd("clear", block())
		}
		top := min(row(), u.Row2)
		a := Area{sheet, top, 1, u.Row2, u.Col2}
		return Cmd("sort", a.String(), letters(1 + r.Intn(u.Col2))[:1]+[]string{"", ":desc"}[r.Intn(2)])
	case 8, 9:
		return Cmd("move", block(), cell())
	case 10:
		return Cmd("copy", block(), cell())
	case 11:
		return Cmd("sheet", "rename", sheet, sheet+"2")
	case 12:
		return Cmd("sheet", "copy", sheet, "Copy "+strconv.Itoa(r.Intn(1000)))
	case 13:
		if len(names) > 1 {
			return Cmd("sheet", "delete", sheet, "--force")
		}
		return Cmd("sheet", "add", "New "+strconv.Itoa(r.Intn(1000)))
	case 14:
		return Cmd("style", block(), "bold", "fill=yellow")
	case 15:
		return Cmd("cond", block(), ">", "3", "fill=red")
	case 16:
		return Command{Words: []string{"write", cell()}, Input: "a\t1\nb\t=1+1\n"}
	case 17:
		return Cmd("note", cell(), "look here")
	case 18:
		return Cmd("clear", block())
	case 19:
		c := Cmd("sheet", "copy", "Stock", "Brought "+strconv.Itoa(r.Intn(1000)), "--from", "stock.xlsx")
		c.Files = map[string][]byte{"stock.xlsx": stock()}
		return c
	}
	c, v := something(r, w)
	if v == "" {
		return Cmd("clear", c)
	}
	return Cmd("set", c, v)
}

// Edits of every kind, one on the version the other left, say and do what they
// do to a file opened again; the Way tells where the cells went; and the
// versions before stay as they were.
func TestEdits(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	var made, led, read, reread atomic.Int64
	eachBook(t, func(t *testing.T, i int, file string) {
		w := opened(t, file)
		if w == nil {
			return
		}
		r := rand.New(rand.NewSource(seed*1000 + int64(i)))
		steps := 12
		if testing.Short() || raceSlow > 1 {
			steps = 4
		}
		versions := []*Workbook{w}
		for n := range steps {
			cmd := anEdit(r, w)
			what := fmt.Sprint("step ", n, ": ", cmd)
			data, err := w.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			again, err := Open(w.Name(), append([]byte(nil), data...))
			if err != nil {
				t.Fatalf("before %s: %v", what, err)
			}
			a, errA := w.Run(cmd)
			b, errB := again.Run(cmd)
			if fmt.Sprint(errA) != fmt.Sprint(errB) {
				t.Fatalf("%s: held %v, reopened %v", what, errA, errB)
			}
			if errA != nil {
				continue
			}
			made.Add(1)
			if a.Said[0].Text != b.Said[0].Text || a.Said[0].Problems != b.Said[0].Problems {
				t.Fatalf("%s: held, it says\n%s\nreopened\n%s", what, a.Said[0].Text, b.Said[0].Text)
			}
			if err := sameCells(a.After, b.After); err != nil {
				t.Fatalf("%s: held and reopened, %v", what, err)
			}
			x, errX := a.After.Bytes()
			y, errY := b.After.Bytes()
			if errX != nil || errY != nil {
				t.Fatal(errX, errY)
			}
			// The full editor numbers new parts in no fixed order: one of a few
			// more goes has to give the same file.
			err = xlsxtest.SameParts(x, y)
			for range 12 {
				if err == nil {
					break
				}
				if c, errC := w.Run(cmd); errC == nil {
					if x, errC = c.After.Bytes(); errC == nil && xlsxtest.SameParts(x, y) == nil {
						err = nil
					}
				}
			}
			if err != nil {
				t.Fatalf("%s: held and reopened, %v", what, err)
			}
			if !reflect.DeepEqual(a.Cells(), b.Cells()) || !reflect.DeepEqual(a.Way, b.Way) {
				t.Fatalf("%s: held, the changes are\n%v\nreopened\n%v", what, a.Cells(), b.Cells())
			}
			led.Add(int64(wayHolds(t, what, a)))
			as, not := formulasHold(t, what, a)
			read.Add(int64(as))
			reread.Add(int64(not))
			if n%4 == 1 {
				if err := sameView(a.After, b.After); err != nil {
					t.Fatalf("%s: held and reopened, %v", what, err)
				}
			}
			if n%4 == 3 {
				if x, y := a.Report(), b.Report(); x != y {
					t.Fatalf("%s: held, the report is\n%s\nreopened\n%s", what, x, y)
				}
			}
			w = a.After
			versions = append(versions, w)
		}
		for n, v := range versions {
			data, err := v.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			now, err := v.state.Grid()
			if err != nil {
				t.Fatal(err)
			}
			read, err := xlsx.NewState(append([]byte(nil), data...)).Grid()
			if err != nil {
				t.Fatal(err)
			}
			for i, sh := range read.Sheets {
				if a, b := beside(sh), beside(now.Sheets[i]); a != b {
					t.Fatalf("version %d of %s is not as it was:\n%s\nnow\n%s", n, sh.Name, a, b)
				}
			}
			if err := sameCells(v, opened2(t, v.Name(), data)); err != nil {
				t.Fatalf("version %d is not as it was: %v", n, err)
			}
			if !reflect.DeepEqual(read.Names, now.Names) {
				t.Fatalf("version %d has other names than it had: %v, not %v", n, now.Names, read.Names)
			}
		}
	})
	t.Logf("%d edits made, %d cells led, %d formulas led and %d not", made.Load(), led.Load(), read.Load(), reread.Load())
	if raceSlow == 1 && !testing.Short() && (made.Load() < 200 || led.Load() < 5000) {
		t.Error("too few to tell")
	}
}

// formulasHold counts the formulas that read, after a change, as its Way says
// they would, and those that do not. Those in cells it wrote are not asked.
func formulasHold(t *testing.T, what string, c *Change) (as, other int) {
	written := map[Place]bool{}
	for _, x := range c.Cells() {
		written[x.Place] = x.Written
	}
	for _, sheet := range c.Before.Sheets() {
		for p, was := range c.Before.Cells(c.Before.Used(sheet)) {
			q, ok := c.Way.To(p)
			if !ok || was.Formula == "" || written[q] {
				continue
			}
			if want, now := c.Way.Formula(was.Formula, p), c.After.Cell(q).Formula; want == now || now == overTable(c, want) || now == overAdded(c, q.Sheet, want) {
				as++
			} else if other++; !strings.Contains(was.Formula, "[") { // a table's, by its name
				t.Errorf("%s: %v %s, led to %v: %s, not %s", what, p, was.Formula, q, want, now)
			}
		}
	}
	return as, other
}

// overTable is a formula led by a change that put rows in at the top of an Excel
// table: a range over the whole of its column takes them in, as in Excel.
func overTable(c *Change, want string) string {
	for _, sheet := range c.Before.Sheets() {
		view, err := c.Before.View(sheet)
		if err != nil {
			continue
		}
		for _, t := range view.Tables {
			first, last := t.Area.Row1, t.Area.Row2
			if t.Header {
				first++
			}
			if t.Totals {
				last--
			}
			now, ok := c.Way.To(Place{Sheet: sheet, Row: first})
			end, _ := c.Way.To(Place{Sheet: sheet, Row: last})
			if !ok || now.Row == first {
				continue
			}
			whole := regexp.MustCompile(fmt.Sprintf(`(\$?[A-Z]+\$?)%d(:\$?[A-Z]+\$?%d\b)`, now.Row, end.Row))
			want = whole.ReplaceAllString(want, fmt.Sprintf("${1}%d${2}", first))
		}
	}
	return want
}

// overAdded is a formula of a sheet, led by a change that added rows below a
// table: a range down to its last row takes them in.
func overAdded(c *Change, sheet, want string) string {
	for _, s := range c.Way.steps {
		if s.Put == nil {
			continue
		}
		last := fmt.Sprint(s.Put.Of.Row1 - 1)
		ranges := regexp.MustCompile(`((?:'[^']+'|[\p{L}\p{N}_.]+)!)?(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?)(\d+)\b`)
		want = ranges.ReplaceAllStringFunc(want, func(x string) string {
			m := ranges.FindStringSubmatch(x)
			on := strings.Trim(strings.TrimSuffix(m[1], "!"), "'")
			if m[3] != last || !strings.EqualFold(cmp.Or(on, sheet), s.Put.Of.Sheet) {
				return x
			}
			return m[1] + m[2] + fmt.Sprint(s.Put.Of.Row2)
		})
	}
	return want
}

// wayHolds checks a change's Way by the cells themselves: each value nobody
// wrote stands where the Way leads.
func wayHolds(t *testing.T, what string, c *Change) (led int) {
	written := map[Place]bool{}
	changed := map[Place]CellChange{}
	for _, x := range c.Cells() {
		changed[x.Place] = x
		written[x.Place] = x.Written
	}
	for _, sheet := range c.Before.Sheets() {
		for p, was := range c.Before.Cells(c.Before.Used(sheet)) {
			q, ok := c.Way.To(p)
			if !ok {
				continue
			}
			if back, ok := c.Way.From(q); !ok || back != p {
				t.Fatalf("%s: %v goes to %v, and from there to %v %v", what, p, q, back, ok)
			}
			now := c.After.Cell(q)
			if _, listed := changed[q]; listed {
				continue
			}
			if now.String() != was.String() {
				t.Fatalf("%s: %v held %q, went to %v, and that holds %q, which no change tells of (%v)", what, p, was, q, now, c.Way.Steps())
			}
			led++
		}
	}
	for _, sheet := range c.After.Sheets() {
		for p, now := range c.After.Cells(c.After.Used(sheet)) {
			if _, listed := changed[p]; listed {
				continue
			}
			if was, ok := c.Way.From(p); !ok || c.Before.Cell(was).String() != now.String() {
				t.Fatalf("%s: %v holds %q, which no change tells of (%v)", what, p, now, c.Way.Steps())
			}
		}
	}
	return led
}

func opened2(t *testing.T, name string, data []byte) *Workbook {
	w, err := Open(name, append([]byte(nil), data...))
	if err != nil {
		t.Fatal(err)
	}
	return w
}

// beside is what a sheet has beside its cells.
func beside(s *grid.Sheet) string {
	var out strings.Builder
	v := reflect.ValueOf(*s)
	for i := range v.NumField() {
		if f := v.Type().Field(i); f.IsExported() {
			fmt.Fprintf(&out, "%s %+v\n", f.Name, v.Field(i).Interface())
		}
	}
	return out.String()
}

// Any number of goroutines work from one version, and from those it leads to:
// each finds what it would have found alone.
func TestTogether(t *testing.T) {
	for _, name := range []string{"paint_openpyxl.xlsx", "orchard.xlsx", "calc.xlsx"} {
		file := filepath.Join("internal/xlsx/testdata", name)
		if _, err := os.Stat(file); err != nil {
			continue
		}
		alone := func(w *Workbook, seed int64) string {
			r := rand.New(rand.NewSource(seed))
			var out strings.Builder
			for range 8 {
				var c *Change
				var err error
				if r.Intn(3) == 0 {
					c, err = w.Run(anEdit(r, w))
				} else if cell, v := something(r, w); v != "" {
					c, err = w.Run(Cmd("set", cell, v))
				}
				if err != nil || c == nil {
					fmt.Fprintln(&out, err)
					continue
				}
				fmt.Fprintln(&out, c.Said, c.Cells(), c.Way.Steps())
				if r.Intn(3) == 0 {
					fmt.Fprintln(&out, c.Report())
				}
				if r.Intn(3) == 0 {
					c.After.Bytes()
				}
				for _, sheet := range w.Sheets() {
					if v, err := w.View(sheet); err == nil {
						for p, s := range v.Seen(Area{sheet, 1, 1, 9, 9}) {
							fmt.Fprint(&out, p, s.Fill, s.By)
						}
					}
				}
				fmt.Fprintln(&out, all(w))
				w = c.After
			}
			return out.String()
		}
		const n = 8
		want := make([]string, n)
		for i := range want {
			want[i] = alone(opened(t, file), int64(i))
		}
		w := opened(t, file)
		var wg sync.WaitGroup
		for i := range n {
			wg.Go(func() {
				if got := alone(w, int64(i)); got != want[i] {
					t.Errorf("%s, %d: together it is\n%.900s\nalone\n%.900s", name, i, got, want[i])
				}
			})
		}
		wg.Wait()
	}
}

// A typed edit gets the book's first stamp when the file is made.
// An insertion below all the data leaves that stamp and the rest
// unchanged, whether the file was requested in between or not.
func TestFirstStamp(t *testing.T) {
	t.Setenv("SHEETS_STREAM", "always")
	for _, written := range []bool{false, true} {
		w := opened(t, "internal/xlsx/testdata/against_rtd2.xlsx")
		if w == nil {
			t.Fatal("cannot open fixture")
		}
		typed, err := w.Run(Cmd("set", "Data!E1", "a word"))
		if err != nil {
			t.Fatal(err)
		}
		w = typed.After
		if written {
			if _, err = w.Bytes(); err != nil {
				t.Fatal(err)
			}
		}
		c, err := w.Run(Cmd("rows", "insert", "Data!4:6"))
		if err != nil {
			t.Fatal(err)
		}
		if c.After != w || !strings.Contains(c.Said[0].Text, "nothing changed") {
			t.Errorf("file requested %v: %s", written, c.Said[0].Text)
		}
	}
}
