package cli

import (
	"fmt"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/xlsx"
)

// A version may be put aside while somebody works on it: what is made of it then is what
// is made of it at any other time. march_floor.xlsx has days in March!B4, whose format
// stays where a share is typed.
func TestPutAsideAtWork(t *testing.T) {
	st := xlsx.NewState(mustRead(t, "../xlsx/testdata/march_floor.xlsx"))
	run, by, err := runOn("a.xlsx", st, []HeldStep{{Args: []string{"style", "March!B8", "bold"}}}, nil, runKind{thin: true})
	if err != nil || by.Why() != "" || !run.After.Unwritten() {
		t.Fatal(err, by.Why())
	}
	run.tell()
	for n := range 60 {
		run.After.PutAside()
		var aside, wg fault.Group
		var done atomic.Bool
		aside.Go("a test", func() {
			for !done.Load() {
				run.After.PutAside()
			}
		})
		for range 2 {
			wg.Go("a test", func() {
				now, _, err := runOn("a.xlsx", run.After, []HeldStep{{Args: []string{"set", "March!B4", "12%"}}}, nil, runKind{thin: true, again: true})
				if err != nil {
					t.Error(err)
					return
				}
				wb, err := now.After.Grid()
				if err != nil {
					t.Error(err)
					return
				}
				if f := wb.Formats[wb.Sheet("March").Get(4, 2).Fmt]; f.Code != "yyyy-mm-dd" {
					t.Errorf("round %d: the format is %q", n, f.Code)
				}
			})
		}
		wg.Wait()
		done.Store(true)
		if aside.Wait(); t.Failed() {
			return
		}
	}
}

// A version made without the rows of its file has its groups, heights and hidden rows
// whenever it is asked: made again once it was put aside, by a run that finds its cell
// to be a typed one, it said that no row had any.
func TestRowsOfAVersionMadeAgain(t *testing.T) {
	st := xlsx.NewState(mustRead(t, "../xlsx/testdata/march_floor.xlsx"))
	run, by, err := runOn("a.xlsx", st, []HeldStep{{Args: []string{"rows", "group", "March!4:6"}}, {Args: []string{"view", "March", "--hide", "9:9"}}}, nil, runKind{thin: true})
	if err != nil || by.Why() != "" {
		t.Fatal(err, by.Why())
	}
	run.tell()
	says := func(st *xlsx.State) string {
		s, err := st.Sight()
		if err != nil {
			t.Fatal(err)
		}
		sh := s.Sheet("March")
		return fmt.Sprint(sh.Rows, sh.Outline)
	}
	want := says(run.After)
	step := []HeldStep{{Args: []string{"set", "March!B4", "5"}}}
	set := func(kind runKind) *xlsx.State {
		r, by, err := runOn("a.xlsx", run.After, step, nil, kind)
		if err != nil || by.Why() != "" {
			t.Fatal(err, by.Why())
		}
		return r.After
	}
	if set(runKind{thin: true}).Unwritten() {
		t.Fatal("the cell is no typed one: this tests nothing")
	}
	now := set(runKind{thin: true, again: true})
	if !now.Unwritten() {
		t.Error("made again it is a version of typed cells")
	}
	now.Again(func(file bool) (*xlsx.State, error) { return set(runKind{thin: !file}), nil })
	if got := says(now); got != want {
		t.Errorf("the rows are %s, not %s", got, want)
	}
	now.PutAside()
	if got := says(now); got != want {
		t.Errorf("put aside and made again, the rows are %s, not %s", got, want)
	}
}
