package xlsx

import (
	"math/rand/v2"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// There is one locked cell in column C, past where a sample would see
// it. The cells the file does not have take their row's or column's lock.
func TestLockedRanges(t *testing.T) {
	b := []byte(`<worksheet><cols><col min="2" max="3" style="1"/></cols><sheetData>
<row r="2" customFormat="1" s="1"><c r="A2"/><c r="B2"/></row>
<row r="4" customFormat="1" s="0"><c r="C4" s="1"/></row>
<row r="5"><c r="C5" s="1"/><c r="E5" s="1"/></row>
<row r="100001"><c r="C100001"/></row></sheetData></worksheet>`)
	s := Sight{palette: &sightPalette{}}
	v, err := s.sheet(readSight(b, true, 0, false, true))
	if err != nil {
		t.Fatal(err)
	}
	l := &Locks{view: v, open: []bool{false, true}, ranges: sqrefRanges("A1:B3 D3:D7 E4:E4")}
	for ref, want := range map[string]bool{"C:C": true, "C1:C100000": false, "A1:C3": false, "A1:C4": true, "D3:E5": true, "D4:E5": false, "D2:XFD2": false} {
		r, err := grid.ParseRange(ref)
		if err != nil {
			t.Fatal(err)
		}
		if got := l.AnyLocked(r); got != want {
			t.Errorf("%s locked: %t, want %t", ref, got, want)
		}
	}
	random := rand.New(rand.NewPCG(1, 2))
	for range 1000 {
		r1, r2, c1, c2 := random.IntN(8)+1, random.IntN(8)+1, random.IntN(6)+1, random.IntN(6)+1
		r := grid.Range{R1: min(r1, r2), R2: max(r1, r2), C1: min(c1, c2), C2: max(c1, c2)}
		any := false
		for row := r.R1; row <= r.R2; row++ {
			for col := r.C1; col <= r.C2; col++ {
				any = any || l.Locked(row, col)
			}
		}
		if got := l.AnyLocked(r); got != any {
			t.Fatalf("%s locked: %t, by cell %t", r, got, any)
		}
	}
}
