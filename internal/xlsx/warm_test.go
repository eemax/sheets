package xlsx

import (
	"fmt"
	"math/rand"
	"runtime"
	"slices"
	"strings"
	"testing"
	"time"
	"weak"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// changedBy is the version a full edit of a held one makes.
func changedBy(t *testing.T, st *State, edit func(a *Auto) error) *State {
	t.Helper()
	b := Hold("/held/warm.xlsx", st)
	defer b.End()
	a, err := OpenState("/held/warm.xlsx", st)
	if err != nil {
		t.Fatal(err)
	}
	if err := edit(a); err != nil {
		t.Fatal(err)
	}
	if err := a.Save(false); err != nil {
		t.Fatal(err)
	}
	after := b.State()
	if after.written() {
		if after, _, err = Guarded(st, after); err != nil {
			t.Fatal(err)
		}
	}
	after.Follow(st)
	return after
}

func typedInto(t *testing.T, st *State) *State {
	return changedBy(t, st, func(a *Auto) error {
		sh := a.Workbook().Sheets[0]
		return a.Set(sh.Name, sh.Used().R2+5, sh.Used().C2+3, input.Value{Kind: grid.Number, Num: 7})
	})
}

// formulaBooks are workbooks whose formulas all have results, and in which
// typing is quick.
func formulaBooks(t *testing.T) []*State {
	t.Helper()
	var out []*State
	for name, data := range fixtures(t) {
		st := NewState(data)
		if f, err := st.factsOf(); err != nil || f.slow != "" || st.grid.Resolver != nil || len(f.reads.keys) < 3 {
			continue
		}
		if _, err := OpenState(name, st); err == nil {
			out = append(out, st)
		}
	}
	if len(out) < 10 {
		t.Fatalf("only %d workbooks", len(out))
	}
	return out
}

func boldIn(a *Auto) error {
	on := true
	_, err := a.Style(a.Workbook().Sheets[0].Name, grid.Range{R1: 1, C1: 1, R2: 2, C2: 2}, &Look{Bold: &on})
	return err
}

func atRest(t *testing.T, w *warmer) {
	t.Helper()
	for range 1000 {
		w.mu.Lock()
		busy := w.busy
		w.mu.Unlock()
		if !busy {
			return
		}
		time.Sleep(5 * time.Millisecond)
	}
	t.Fatal("it never rests")
}

// What a workbook's formulas read goes on to the versions made of it: after a
// change that leaves them as they are none is read again, however the next cell
// is typed.
func TestNothingReadAgain(t *testing.T) {
	books := formulaBooks(t)
	for name, edit := range map[string]func(a *Auto) error{
		"style": boldIn,
		"cond": func(a *Auto) error {
			_, err := a.Cond(a.Workbook().Sheets[0].Name, grid.Range{R1: 1, C1: 1, R2: 2, C2: 2}, []string{">", "3", "fill=red"})
			return err
		},
		"note": func(a *Auto) error { return a.SetNote(a.Workbook().Sheets[0].Name, 1, 1, "a", "b") },
	} {
		for _, st := range books {
			at := readings.Load()
			next := changedBy(t, st, edit)
			f, err := next.factsOf()
			if err != nil {
				t.Fatal(err)
			}
			if n := readings.Load() - at; n != 0 {
				t.Errorf("%s: the formulas were read %d times", name, n)
			}
			if f.slow != "" {
				t.Errorf("%s: typing is slow after it: %s", name, f.slow)
			}
			if typedInto(t, next).written() {
				t.Errorf("%s: the first typed cell is written at once", name)
			}
		}
	}
}

// The version made last is made ready beside, those before it not; versions in
// the middle of a run are laid down; and none is kept from being let go.
func TestWarming(t *testing.T) {
	first := formulaBooks(t)[0]
	middle := changedBy(t, first, boldIn)
	middle.shelf = nil // as one a run went through
	last := changedBy(t, middle, func(a *Auto) error { return a.SetNote(a.Workbook().Sheets[0].Name, 1, 1, "a", "b") })
	if last.facts != nil || last.loose == nil {
		t.Fatal("it is ready, or its file put together, without anybody asking")
	}
	last.Follow(first)
	last.Warming([]*State{middle})
	atRest(t, last.shelf.warm)
	if last.facts == nil || last.grid == nil || last.loose != nil || last.data == nil {
		t.Error("the last version is not ready")
	}
	if len(last.facts.data) == 0 || &last.facts.data[0] != &last.data[0] {
		t.Error("what is known of it goes by the file as it was first written")
	}
	if middle.facts != nil || middle.grid != nil || middle.loose != nil || isLoose(middle.data) || middle.data == nil {
		t.Error("a version in the middle was made ready, or is not laid down")
	}
	typed := typedInto(t, last)
	if typed.facts == nil {
		t.Error("the first typed cell is not a quick one")
	}

	// A change begun stops what is still to do; the version it makes comes next.
	data, err := changedBy(t, last, boldIn).Data()
	if err != nil {
		t.Fatal(err)
	}
	a := NewState(data)
	a.Follow(last)
	w := a.shelf.warm
	w.mu.Lock()
	w.busy = true // nobody at work: the pieces are done here
	w.mu.Unlock()
	a.Warming(nil)
	if !w.step() || a.grid == nil {
		t.Error("its cells are not read first")
	}
	if !a.Begin() || w.step() || a.facts != nil {
		t.Error("it goes on after a change began")
	}
	if a.Begin() {
		t.Error("there is still something to go on with")
	}

	// A program lets go.
	gone := changedBy(t, last, boldIn)
	w.mu.Lock()
	w.busy = true
	w.mu.Unlock()
	gone.Warming(nil)
	p := weak.Make(gone)
	w.mu.Lock()
	kept := w.next
	w.mu.Unlock()
	gone.shelf.mu.Lock()
	gone.shelf.list = nil
	gone.shelf.mu.Unlock()
	gone = nil
	for range 20 {
		runtime.GC()
		if p.Value() == nil {
			break
		}
		time.Sleep(5 * time.Millisecond)
	}
	if kept.Value() != nil {
		t.Error("what is to be made ready keeps a version")
	}
	if w.step() {
		t.Error("it works for a program that let go")
	}
}

// What is known of formulas written one after the other, in layers, is what
// reading the workbook they leave says of it.
func TestReadingLaid(t *testing.T) {
	was := ownMost
	defer func() { ownMost = was }()
	ownMost = 3
	r := rand.New(rand.NewSource(3))
	layers, compared := 0, 0
	for _, st := range formulaBooks(t) {
		sh := st.grid.Sheets[0]
		u := sh.Used()
		for range 24 {
			row, col := 1+r.Intn(u.R2+3), 1+r.Intn(u.C2+3)
			v := input.Value{Formula: grid.CellName(1+r.Intn(u.R2+3), u.C2+5) + "+1"}
			switch r.Intn(4) {
			case 0:
				v = input.Value{Kind: grid.Number, Num: 4}
			case 1:
				v = input.Value{Formula: "SUM(" + grid.Range{R1: 1, C1: u.C2 + 5, R2: 1 + r.Intn(9), C2: u.C2 + 6}.String() + ")"}
			}
			b := Hold("/held/laid.xlsx", st)
			a, err := OpenState("/held/laid.xlsx", st)
			if err == nil {
				if err = a.Set(sh.Name, row, col, v); err == nil {
					err = a.Save(false)
				}
			}
			next := b.State()
			b.End()
			if err != nil || next.quick == nil || next.facts == nil {
				continue // a table's cell, say
			}
			st = next
		}
		if st.facts == nil || st.facts.reads == nil {
			continue
		}
		layers = max(layers, len(st.facts.reads.laid))
		data, err := st.Data()
		if err != nil {
			t.Fatal(err)
		}
		again := NewState(data)
		sorted := func(at []CellAt) string {
			var out []string
			for _, x := range at {
				out = append(out, fmt.Sprint(x))
			}
			slices.Sort(out)
			return strings.Join(out, " ")
		}
		for row := 1; row <= min(u.R2+3, 40); row++ {
			for col := 1; col <= min(u.C2+6, 20); col++ {
				r1, p1, err1 := st.ReadBy(sh.Name, row, col)
				r2, p2, err2 := again.ReadBy(sh.Name, row, col)
				if err1 != nil || err2 != nil {
					t.Fatal(err1, err2)
				}
				if sorted(r1) != sorted(r2) || sorted(p1) != sorted(p2) {
					t.Fatalf("%s is read by %s (%s), and by the file %s (%s)", grid.CellName(row, col), sorted(r1), sorted(p1), sorted(r2), sorted(p2))
				}
				compared++
			}
		}
	}
	if layers < 3 || compared < 1000 {
		t.Errorf("%d layers and %d cells compared are too few to tell", layers, compared)
	}
}
