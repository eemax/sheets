package sheets

import (
	"bytes"
	"errors"
	"fmt"
	"io/fs"
	"maps"
	"math"
	"os"
	"path/filepath"
	"regexp"
	"runtime"
	"slices"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/xlsx"
)

// sources goes through the module's own code.
func sources(t *testing.T, fn func(file, text string)) {
	t.Helper()
	err := filepath.WalkDir(".", func(p string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if d.IsDir() {
			switch filepath.ToSlash(p) {
			case "scripts", "internal/fuzz", "internal/fault", "internal/instant", "internal/compare", "internal/xlsxtest", ".claude", ".git":
				return fs.SkipDir
			}
			return nil
		}
		if strings.HasSuffix(p, ".go") && !strings.HasSuffix(p, "_test.go") {
			b, err := os.ReadFile(p)
			if err != nil {
				return err
			}
			fn(p, string(b))
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
}

// A panic in a goroutine ends the program whoever waits for it: each is started
// where that is seen to.
func TestNoBareGoroutines(t *testing.T) {
	bare := regexp.MustCompile(`(?m)^.*(\bgo func\b|\bgo [\w.]+\(|sync\.WaitGroup\)?\.Go|\.Go\(func).*$`)
	bareOnce := regexp.MustCompile(`\bsync\.Once\b`)
	sources(t, func(file, text string) {
		for _, line := range bare.FindAllString(text, -1) {
			if !strings.HasPrefix(strings.TrimSpace(line), "//") {
				t.Errorf("%s: %s: start it with internal/fault, which sees to a panic in it", file, strings.TrimSpace(line))
			}
		}
		if bareOnce.MatchString(text) {
			t.Errorf("%s: a sync.Once takes what went wrong halfway for done: use fault.Once", file)
		}
	})
}

// faultBooks are workbooks that have every goroutine there is at work.
func faultBooks(t *testing.T) (large, table []byte) {
	t.Helper()
	var in strings.Builder
	in.WriteString("No\tName\tUnits\tDouble\n")
	for i := 2; i <= 8000; i++ {
		fmt.Fprintf(&in, "%d\tname %d of many\t%d\t=C%d*2\n", i, i%9000, i*7%1000, i)
	}
	w, _ := New("Big.xlsx")
	c, err := w.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()}, Cmd("set", "S!F1", "=SUM(D2:D8000)"), Cmd("fmt"))
	if err != nil {
		t.Fatal(err)
	}
	if large, err = c.After.Bytes(); err != nil {
		t.Fatal(err)
	}
	return large, []byte(strings.ReplaceAll(in.String(), "\t", ","))
}

// Whatever goes wrong within sheets, in a goroutine of its own too, the program goes on:
// it is told in an error with the name of the file or the command, and the
// workbook is as it was.
func TestFaultsAreErrors(t *testing.T) {
	defer fault.Loud(false)()
	var places []string
	named := regexp.MustCompile(`(?:\.Go|fault\.At)\(\s*"([^"]+)"`)
	sources(t, func(_, text string) {
		for _, m := range named.FindAllStringSubmatch(text, -1) {
			places = append(places, m[1])
		}
	})
	slices.Sort(places)
	places = slices.Compact(places)
	large, table := faultBooks(t)
	bare := unsettled(t, 12000, "A%d*2", false)
	sound, err := Open("Big.xlsx", large)
	if err != nil {
		t.Fatal(err)
	}
	first := Area{"S", 1, 1, 40, 6}
	shows := func(w *Workbook) string {
		var b strings.Builder
		for p, c := range w.Cells(first) {
			fmt.Fprintln(&b, p, c.Shown(), c.Formula)
		}
		return b.String()
	}
	want := shows(sound)
	defer xlsx.WriteAfter.Store(xlsx.WriteAfter.Swap(int64(20 * time.Millisecond)))

	// What a program does in a session; each gives what was said to be wrong.
	quick := func(w *Workbook) error { _, err := w.Run(Cmd("set", "S!C5", "12")); return err }
	tasks := []struct {
		name string
		do   func() error
	}{
		{"open", func() error { _, err := Open("Big.xlsx", large); return err }},
		{"begin", func() error {
			w, err := Begin("Big.xlsx", large)
			if err != nil {
				return err
			}
			_, err = w.First("S")
			w.Cell(Place{"S", 3, 4})
			return errors.Join(err, w.Wait(), w.Fault())
		}},
		{"csv", func() error {
			w, err := Begin("Big.csv", table)
			if err != nil {
				return err
			}
			return w.Wait()
		}},
		{"type", func() error {
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			for i := range 8 { // more versions than stay at hand
				c, err := w.Run(Cmd("set", "S!C5", fmt.Sprint(i)))
				if err != nil {
					return err
				}
				w = c.After
			}
			return nil
		}},
		{"edit", func() error {
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			c, err := w.Run(Cmd("set", "S!C5", "12"), Cmd("rows", "insert", "S!9"), Cmd("sort", "S!A1:D8000", "Units"), Cmd("style", "S!A3", "bold"), Cmd("sheet", "copy", "S", "T"))
			if err != nil {
				return err
			}
			_, err = c.After.Bytes()
			said := c.Report()
			if strings.Contains(said, "could not be made") {
				err = errors.Join(err, errors.New("Big.xlsx: "+said))
			}
			_, more := c.After.Run(Cmd("check"))
			c.Cells()
			return errors.Join(err, more, c.After.Fault(), c.Before.Fault())
		}},
		{"full", func() error {
			t.Setenv("SHEETS_STREAM", "never")
			defer os.Unsetenv("SHEETS_STREAM")
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			c, err := w.Run(Cmd("set", "S!C5", "12"), Cmd("style", "S!A3", "bold"))
			if err != nil {
				return err
			}
			_, err = c.After.Bytes()
			return err
		}},
		{"rest", func() error { // the file is written while nobody works
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			c, err := w.Run(Cmd("style", "S!A3", "bold"))
			if err != nil {
				return err
			}
			time.Sleep(300 * time.Millisecond)
			_, err = c.After.Bytes()
			return err
		}},
		{"ask", func() error {
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			_, a := w.Filter("S", Condition{Words: "Units > 100"})
			_, b := w.Choices("S", "Name")
			_, c := w.Order("S", "Units")
			w.ReadBy(Place{"S", 3, 3})
			return errors.Join(a, b, c, w.Fault())
		}},
		{"other", func() error {
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			as, _, err := w.As("Big.csv")
			if err != nil {
				return err
			}
			if _, _, err = w.AsLike(as); err != nil {
				return err
			}
			_, err = Query("SELECT Units FROM S LIMIT 3", map[string]*Workbook{"big": w})
			return err
		}},
		{"within", func() error {
			w, err := Open("Big.xlsx", large)
			if err != nil {
				return err
			}
			_, err = Within(t.Context(), func() (*Change, error) { return w.Run(Cmd("set", "S!C5", "12")) })
			return err
		}},
		{"settle", func() error { // every row is written, by the streaming editor
			w, err := Open("Big.xlsx", bare)
			if err != nil {
				return err
			}
			s, err := w.Settle()
			if err != nil {
				return err
			}
			return s.Fault()
		}},
		{"why", func() error {
			w, _ := New("Big.xlsx")
			c, err := w.Run(Cmd("set", "Sheet1!A1", `=CUBEVALUE("x",1)`), Cmd("set", "Sheet1!A2", "=A1+1"))
			if err != nil {
				return err
			}
			if why, from := c.After.Why(Place{"Sheet1", 2, 1}); why == "" || from.Row != 1 {
				err = errors.New("no reason was given")
			}
			return errors.Join(c.After.Fault(), err)
		}},
	}
	// Which place each task goes by.
	by := map[string][]int{}
	var mu sync.Mutex // one for all: what goes on beside a task may outlast it
	for i, task := range tasks {
		started := time.Now()
		back := fault.Meet(func(place string) {
			mu.Lock()
			defer mu.Unlock()
			if !slices.Contains(by[place], i) {
				by[place] = append(by[place], i)
			}
		})
		if err := task.do(); err != nil {
			t.Fatalf("%s: %v", task.name, err)
		}
		t.Logf("%s: %v", task.name, time.Since(started).Round(time.Millisecond))
		time.Sleep(200 * time.Millisecond) // what goes on beside
		back()
	}
	// What only makes the next thing sooner says nothing where it fails.
	beside := []string{"reading a .csv file", "what the next edit needs", "letting go of a version", "reading the cells next", "unpacking the largest sheet", "a file written ahead"}
	for _, place := range places {
		if place == "packing a part" { // of the command line's files: a held one is put together otherwise
			continue
		}
		if place == "asking a disk for a file" { // of the undo journal, which a held workbook has none of (TestTidyFault)
			continue
		}
		if place == "ending on a signal" || place == "the look for a new version" { // of the program alone (TestLookFault)
			continue
		}
		if (place == "work side by side" || place == "what a change did") && runtime.GOMAXPROCS(0) == 1 { // done in turn there
			continue
		}
		mu.Lock()
		goBy := slices.Clone(by[place])
		mu.Unlock()
		if len(goBy) == 0 {
			t.Errorf("no task goes by %q", place)
			continue
		}
		began := time.Now()
		back := fault.Meet(func(at string) {
			if at == place {
				var m map[string]int
				m[place]++ // a nil map: a panic of Go's own
			}
		})
		// A task may come by it only in what goes on beside, for the next thing: then
		// another of them says it.
		said := false
		for _, i := range goBy {
			task := tasks[i]
			done := make(chan error, 1)
			go func() { done <- task.do() }()
			select {
			case err := <-done:
				said = err != nil
				switch {
				case err == nil:
				case !fault.Is(err) && !strings.Contains(err.Error(), "could not be made"):
					t.Errorf("%s, %q: %v", task.name, place, err)
				case !regexp.MustCompile(`Big|set|rows|sort|style|sheet|check|fmt|query`).MatchString(err.Error()):
					t.Errorf("%s, %q: neither file nor command is named: %v", task.name, place, err)
				}
			case <-time.After(5 * time.Minute):
				t.Errorf("%s: %q went wrong, and somebody waits for it", task.name, place)
				said = true
			}
			if said || slices.Contains(beside, place) {
				break
			}
		}
		if !said && !slices.Contains(beside, place) {
			t.Errorf("%q went wrong, and nothing was said", place)
		}
		// The one held meanwhile.
		if place != "a cell" {
			_ = quick(sound)
		}
		back()
		if got := shows(sound); got != want {
			t.Errorf("after %q the workbook held shows something else", place)
		}
		c, err := sound.Run(Cmd("set", "S!C5", "12"))
		if err != nil {
			t.Errorf("after %q nothing can be typed: %v", place, err)
			continue
		}
		if b, err := c.After.Bytes(); err != nil || bytes.Equal(b, large) {
			t.Errorf("after %q nothing is saved: %v", place, err)
		}
		t.Logf("%q: %v", place, time.Since(began).Round(time.Millisecond))
	}
}

// One fault, at the nth piece of work of its kind that begins after a workbook was
// opened: Run, Bytes or Fault says so, or the version left is what it would have been.
// The one held is as it was, and the same commands made again give what they do.
func TestFaultDuringAnEditIsTold(t *testing.T) {
	defer fault.Loud(false)()
	shows := func(w *Workbook) string {
		var b strings.Builder
		for _, s := range w.Sheets() {
			fmt.Fprintln(&b, s, w.Used(s))
			for p, c := range w.Cells(w.Used(s)) {
				fmt.Fprintln(&b, p, c.Shown(), c.Formula, c.Unknown)
			}
		}
		return b.String()
	}
	var in strings.Builder
	in.WriteString("Name\tUnits\tDouble\n")
	for i := 2; i <= 30; i++ {
		fmt.Fprintf(&in, "n%d\t%d\t=B%d*2\n", i%7, i*7%100, i)
	}
	told := map[string]bool{}
	for _, name := range []string{"Book.xlsx", "Book.csv"} {
		empty, _ := New(name)
		c, err := empty.Run(Command{Words: []string{"write", "A1"}, Input: in.String()})
		if name == "Book.xlsx" {
			c, err = empty.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()})
		}
		if err != nil {
			t.Fatal(err)
		}
		data, err := c.After.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		for _, line := range []string{"set B3 12", "sort A1:C30 Units", "rows insert 9", "style A3 bold"} {
			cmds, err := Parse(line)
			if err != nil {
				t.Fatal(err)
			}
			if name == "Book.csv" && line == "style A3 bold" {
				continue
			}
			w := mustOpenAs(t, name, data)
			held := shows(w)
			var mu sync.Mutex
			times := map[string]int{}
			back := fault.Meet(func(place string) { mu.Lock(); times[place]++; mu.Unlock() })
			c, err := w.Run(cmds...)
			if err != nil {
				t.Fatalf("%s, %s: %v", name, line, err)
			}
			want := shows(c.After)
			_, _ = c.After.Bytes()
			c.Cells()
			back()
			mu.Lock()
			places := maps.Clone(times)
			mu.Unlock()
			for place, n := range places {
				if place == "a cell" { // as many as there are
					n = 1
				}
				for nth := 1; nth <= min(n, 4); nth++ {
					w := mustOpenAs(t, name, data)
					var met atomic.Int64
					back := fault.Meet(func(at string) {
						if at == place && met.Add(1) == int64(nth) {
							panic("made")
						}
					})
					c, err := w.Run(cmds...)
					if err == nil {
						_, err = c.After.Bytes()
						got := shows(c.After)
						c.Cells()
						if err = errors.Join(err, c.After.Fault()); err == nil && got != want {
							t.Errorf("%s, %s: %q, number %d, went wrong, nothing says so, and the workbook left shows\n%s", name, line, place, nth, got)
						}
					}
					back()
					if err != nil {
						told[place] = true
						if stack, ok := Faulted(err); !ok || !bytes.Contains(stack, []byte("fault_test.go")) {
							t.Errorf("%s, %s, %q: not told to be a fault, or not where: %v", name, line, place, err)
						}
					}
					if shows(w) != held {
						t.Errorf("%s, %s: after %q the workbook held shows something else", name, line, place)
					}
					if c, err := w.Run(cmds...); err != nil || shows(c.After) != want {
						t.Errorf("%s, %s: after %q the same gives something else: %v", name, line, place, err)
					}
				}
			}
		}
	}
	if len(told) < 4 {
		t.Errorf("only %v were told of", told)
	}
	_, err := mustOpenAs(t, "Book.csv", []byte("a,b\n1,2\n")).Run(Cmd("nonsense"))
	if _, ok := Faulted(err); ok || err == nil {
		t.Errorf("a refusal is taken for a fault: %v", err)
	}
}

func mustOpenAs(t *testing.T, name string, data []byte) *Workbook {
	t.Helper()
	w, err := Open(name, data)
	if err != nil {
		t.Fatal(err)
	}
	return w
}

// What a version is read for before anybody asks is read again by who asks, where that
// went wrong; and where it goes wrong again, what has no error to give is told by Fault.
func TestFaultInReadingAVersionIsTold(t *testing.T) {
	defer fault.Loud(false)()
	w := asks(t, "t.xlsx", "Name\tN\na\t1\nb\t2\n")
	var on atomic.Bool
	defer fault.Meet(func(place string) {
		if on.Load() && place == "a sheet" {
			panic("made")
		}
	})()
	c, err := w.Run(Cmd("set", "S!A1", "Title"), Cmd("style", "S!A1", "bold"))
	if err != nil {
		t.Fatal(err)
	}
	b, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	for what, ask := range map[string]func(w *Workbook) bool{ // whether the answer owns up by itself
		"Cell": func(w *Workbook) bool { return w.Cell(Place{"S", 1, 1}).Unknown },
		"Cells": func(w *Workbook) bool {
			n := 0
			for range w.Cells(Area{"S", 1, 1, 9, 9}) {
				n++
			}
			return n == 0
		},
		"Used":   func(w *Workbook) bool { return w.Used("S").Row2 == 0 },
		"Reads":  func(w *Workbook) bool { _, all := w.Reads(Place{"S", 1, 1}); return !all },
		"ReadBy": func(w *Workbook) bool { w.ReadBy(Place{"S", 1, 1}); return true },
		"Sheets": func(w *Workbook) bool { return len(w.Sheets()) == 0 },
	} {
		on.Store(true)
		w, err := Begin("t.xlsx", b) // its reading goes wrong, once the names are known or before
		if err != nil {
			t.Fatalf("%s: %v", what, err)
		}
		_ = w.Wait()
		if !ask(w) || w.Fault() == nil {
			t.Errorf("%s: it gives an answer, and Fault says %v", what, w.Fault())
		} else if _, ok := Faulted(w.Fault()); !ok || !strings.HasPrefix(w.Fault().Error(), "t.xlsx: ") {
			t.Errorf("%s: %v", what, w.Fault())
		}
		on.Store(false)
	}
}

// One fault while an older version is read again, whose cells were let go, or a .csv file
// or a report: who asked is told, and who asks next has what it was. One that comes back
// each time does not have a large file read for each cell of a screen.
func TestOneFaultDoesNotLast(t *testing.T) {
	defer fault.Loud(false)()
	for name, place := range map[string]string{"t.xlsx": "a sheet", "t.csv": "cells of a .csv file"} {
		sheet := strings.TrimSuffix(asks(t, name, "Name\tN\na\t1\nb\t2\n").Sheets()[0], "!")
		b, err := asks(t, name, "Name\tN\na\t1\nb\t2\n").Bytes()
		if err != nil {
			t.Fatal(err)
		}
		at := func(row int) string { return fmt.Sprintf("%s!A%d", sheet, row) }
		line := func(row int) string { return fmt.Sprintf("%s!%d", sheet, row) }
		older := func() *Workbook { // nobody asked it for its cells, or they were let go
			first := mustOpenAs(t, name, b)
			c, err := first.Run(Cmd("set", at(2), "x"), Cmd("rows", "insert", line(2)))
			if err != nil {
				t.Fatal(err)
			}
			if name == "t.csv" {
				return c.After
			}
			// Not the first of all: its cells stay at hand. Of one that was not written they
			// are made again by its commands.
			old := c.After
			if _, err := old.Bytes(); err != nil {
				t.Fatal(err)
			}
			history := []*Change{c} // which a program holds
			for i := range 12 {
				d, err := c.After.Run(Cmd("rows", "insert", line(i+2)))
				if err != nil {
					t.Fatal(err)
				}
				d.After.Cell(Place{sheet, 1, 1})
				c, history = d, append(history, d)
			}
			for wait := time.Now(); old.state.HasCells(); time.Sleep(time.Millisecond) {
				if time.Since(wait) > time.Minute {
					t.Fatal("its cells are not let go")
				}
			}
			runtime.KeepAlive(history)
			return old
		}
		wrong := func(times int64) (met *atomic.Int64, back func()) {
			met = &atomic.Int64{}
			return met, fault.Meet(func(p string) {
				if p == place && met.Add(1) <= times {
					panic("made")
				}
			})
		}
		for how, ask := range map[string]func(w *Workbook) error{
			"Cell": func(w *Workbook) error {
				if !w.Cell(Place{sheet, 1, 1}).Unknown {
					return nil
				}
				return w.Fault()
			},
			"View": func(w *Workbook) error { _, err := w.View(sheet); return err },
			"Wait": func(w *Workbook) error { return w.Wait() },
			"Run":  func(w *Workbook) error { _, err := w.Run(Cmd("rows", "insert", line(1))); return err },
		} {
			if name == "t.csv" && how == "Run" { // which reads the file for itself
				continue
			}
			w := older()
			met, back := wrong(1)
			err := ask(w)
			if _, ok := Faulted(err); !ok || met.Load() == 0 {
				t.Errorf("%s, %s: met %d times, and told %v", name, how, met.Load(), err)
			}
			if got := w.Cell(Place{sheet, 1, 1}); got.Text != "Name" {
				t.Errorf("%s, %s: then A1 is %q, unknown %v", name, how, got.Text, got.Unknown)
			}
			if len(w.Sheets()) != 1 || w.Used(sheet).Row2 < 3 {
				t.Errorf("%s, %s: then it has sheets %q and uses %v", name, how, w.Sheets(), w.Used(sheet))
			}
			if c, err := w.Run(Cmd("rows", "insert", line(1))); err != nil || c.After.Cell(Place{sheet, 2, 1}).Text != "Name" {
				t.Errorf("%s, %s: then a row inserted gives %v", name, how, err)
			}
			back()
		}
		w := older()
		met, back := wrong(math.MaxInt64)
		for range 600 {
			if !w.Cell(Place{sheet, 1, 1}).Unknown {
				t.Fatalf("%s: a cell of what cannot be read is known", name)
			}
		}
		back()
		if n := met.Load(); n > 5 {
			t.Errorf("%s: read %d times for 600 cells", name, n)
		}
	}
	w := asks(t, "t.xlsx", "Name\tN\na\t1\nb\t2\n")
	run := func() *Change {
		c, err := w.Run(Cmd("set", "S!B2", "7"))
		if err != nil {
			t.Fatal(err)
		}
		return c
	}
	want := run().Report()
	c := run()
	var met atomic.Int64
	defer fault.Meet(func(p string) {
		if p == "a report" && met.Add(1) == 1 {
			panic("made")
		}
	})()
	if said := c.Report(); !strings.Contains(said, "could not be made") || c.After.Fault() == nil {
		t.Errorf("a report that went wrong says %q", said)
	}
	if said := c.Report(); said != want {
		t.Errorf("made again it is %q, not %q", said, want)
	}
}

// Why and Query after a fault answer as they would have without one, and say it meanwhile.
func TestWhyAndQueryAfterAFault(t *testing.T) {
	defer fault.Loud(false)()
	empty, _ := New("Book.xlsx")
	c, err := empty.Run(Command{Words: []string{"write", "S!A1"}, Input: "Nr\tCube\tOn\n5\t=CUBEVALUE(\"x\",A2)\t=B2+1\n"})
	if err != nil {
		t.Fatal(err)
	}
	data, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	w := mustOpenAs(t, "Book.xlsx", data)
	at := Place{"S", 2, 3}
	want, from := w.Why(at)
	if want == "" || from != (Place{"S", 2, 2}) {
		t.Fatalf("%q from %v", want, from)
	}
	ask := func(w *Workbook) (*Answer, error) {
		return Query("SELECT Nr FROM S", map[string]*Workbook{"book": w})
	}
	breaks := func(place string) func() {
		return fault.Meet(func(at string) {
			if at == place {
				panic("made to fail")
			}
		})
	}
	for _, seen := range []bool{false, true} { // whether its results were worked out before
		w := mustOpenAs(t, "Book.xlsx", data)
		if seen {
			w.Cell(at)
		}
		back := breaks("why a result is unknown")
		if says, _ := w.Why(at); says != "" || w.Fault() == nil {
			t.Errorf("a fault in Why: %q, %v", says, w.Fault())
		}
		back()
		if says, of := w.Why(at); says != want || of != from {
			t.Errorf("after a fault: %q from %v", says, of)
		}
		back = breaks("a query")
		if a, err := ask(w); a != nil || !fault.Is(err) {
			t.Errorf("a fault in Query: %v, %v", a, err)
		}
		back()
		if a, err := ask(w); err != nil || len(a.Rows) != 1 {
			t.Errorf("after a fault: %v, %v", a, err)
		}
	}
}
