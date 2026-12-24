package cli

import (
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
