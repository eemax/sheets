package xlsx

import (
	"bytes"
	"os"
	"testing"
	"time"
)

// A version put aside lets go of its cells and keeps its rules.
func TestUnloadKeepsRules(t *testing.T) {
	data, err := os.ReadFile("testdata/paint_openpyxl.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	st := NewState(data)
	wb, err := st.Grid()
	if err != nil {
		t.Fatal(err)
	}
	var on string
	for _, s := range wb.Sheets {
		if rs, err := st.Rules(s.Name); err != nil {
			t.Fatal(err)
		} else if len(rs) > 0 && on == "" {
			on = s.Name
		}
	}
	if on == "" {
		t.Fatal("the workbook has no rules")
	}
	was, _ := st.Rules(on)
	st.unload()
	if st.read() != nil {
		t.Error("its cells are still at hand")
	}
	if now, err := st.Rules(on); err != nil || len(now) != len(was) || &now[0] != &was[0] {
		t.Errorf("its rules are read again: %d, were %d, %v", len(now), len(was), err)
	}
}

// Of a long history the versions used last stay at hand, and the first one does beside
// them, though nobody used it since: all others come from it.
func TestShelfKeepsTheFirst(t *testing.T) {
	data, err := os.ReadFile("testdata/tables.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	var all []*State
	for i := range shelved + 4 {
		st := NewState(bytes.Clone(data))
		if i == 0 {
			st.Follow(nil)
		} else {
			st.Follow(all[i-1])
		}
		if _, err := st.Grid(); err != nil {
			t.Fatal(err)
		}
		all = append(all, st)
	}
	atHand := func() (out []int) {
		for i, st := range all {
			st.gridMu.Lock()
			if st.grid != nil {
				out = append(out, i)
			}
			st.gridMu.Unlock()
		}
		return out
	}
	// Those put aside let go beside this one's work.
	for end := time.Now().Add(time.Minute); len(atHand()) > shelved+1 && time.Now().Before(end); {
		time.Sleep(time.Millisecond)
	}
	now := atHand()
	if len(now) != shelved+1 || now[0] != 0 || now[1] != len(all)-shelved {
		t.Errorf("the versions %v of %d are at hand, want the first and the last %d", now, len(all), shelved)
	}
}
