package cli

import (
	"bytes"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// What is out of sight is found the same from a file read for its lines alone, as a
// large one is, as from one read whole; also where the filters of two tables hide
// rows beside each other.
func TestOutOfSightLargeAsSmall(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	books := map[string][]byte{}
	for _, how := range []string{"filter", "by hand", "folded", "columns"} {
		books[how] = sightBook(t, how)
	}
	f := excelize.NewFile()
	f.SetSheetName("Sheet1", "Data")
	for r := 1; r <= 9; r++ {
		row := []any{fmt.Sprint("a", r), r % 2, nil, fmt.Sprint("b", r), r % 3}
		if r == 1 {
			row = []any{"A", "B", nil, "C", "D"}
		}
		f.SetSheetRow("Data", grid.CellName(r, 1), &row)
		f.SetRowVisible("Data", r, r == 1 || r%6 == 1)
	}
	for i, at := range []string{"A1:B9", "D1:E9"} {
		if err := f.AddTable("Data", &excelize.Table{Range: at, Name: []string{"Left", "Right"}[i]}); err != nil {
			t.Fatal(err)
		}
	}
	b, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	two := b.Bytes()
	for _, c := range [][]string{{"Left", "B = 1"}, {"Right", "D = 1"}} { // one after the other
		path := filepath.Join(t.TempDir(), "two.xlsx")
		if err := os.WriteFile(path, two, 0o644); err != nil {
			t.Fatal(err)
		}
		var out bytes.Buffer
		if code := Main([]string{"filter", path, c[0], c[1]}, strings.NewReader(""), &out, &out); code != 0 {
			t.Fatal(out.String())
		}
		if two, err = os.ReadFile(path); err != nil {
			t.Fatal(err)
		}
	}
	books["two filters"] = two
	for name, book := range books {
		wb, err := xlsx.ReadBytes(book)
		if err != nil {
			t.Fatal(err)
		}
		s := newSession("book.xlsx")
		s.after, s.hides = book, true
		s.written[cellPos{"data", 5, 2}] = "Data"
		s.given = []xlsx.Given{{Sheet: "Data", Range: grid.Range{R1: 2, C1: 1, R2: 9, C2: 4}}, {Sheet: "Data", Range: grid.Range{R1: 4, C1: 1, R2: 7, C2: 5}, Copied: true},
			{Sheet: "Deals", Range: grid.Range{R1: 1, C1: 1, R2: 9, C2: 2}}, {Sheet: "Away", Range: grid.Range{R1: 1, C1: 1, R2: 1, C2: 2}}}
		order := map[string]int{"data": 1, "deals": 2, "away": 3}
		whole, lines := s.outOfSight(order, wb), s.outOfSight(order, nil)
		if len(whole) < 2 || !reflect.DeepEqual(whole, lines) {
			t.Errorf("%s: read whole\n%+v\nby its lines\n%+v", name, whole, lines)
		}
		if name == "two filters" {
			by := ""
			for _, o := range whole {
				by += o.By + "; "
			}
			if !strings.Contains(by, "table Left") || !strings.Contains(by, "table Right") {
				t.Errorf("%s: by %s", name, by)
			}
		}
	}
}

// The cells an earlier step gave something stand where each of them would go by
// itself.
func TestGivenMoves(t *testing.T) {
	rng := rand.New(rand.NewSource(1))
	n := func(k int) int { return 1 + rng.Intn(k) }
	block := func() grid.Range {
		r, c := n(9), n(9)
		return grid.Range{R1: r, C1: c, R2: r + rng.Intn(5), C2: c + rng.Intn(5)}
	}
	for range 5000 {
		op := xlsx.LineOp{Sheet: "S", Cols: rng.Intn(2) == 0, At: n(12), N: n(4)}
		switch rng.Intn(6) {
		case 0:
			op.N = -op.N
		case 1:
			b := block()
			op.N = -op.N
			if op.Cols {
				op.R1, op.R2 = b.R1, b.R2
			} else {
				op.C1, op.C2 = b.C1, b.C2
			}
		case 2:
			b := block()
			if op.Cols {
				op.R1, op.R2 = b.R1, b.R2
			} else {
				op.C1, op.C2 = b.C1, b.C2
			}
		case 3:
			op = xlsx.LineOp{Sheet: "S", Move: true, Src: block(), To: []string{"S", "T"}[rng.Intn(2)], DR: rng.Intn(6), DC: rng.Intn(6)}
		case 4:
			op = xlsx.LineOp{Sheet: "S", Rename: "Other", Gone: rng.Intn(2) == 0}
		}
		given := []xlsx.Given{{Sheet: "S", Range: block()}, {Sheet: "T", Range: block()}}
		want, got := map[cellPos]bool{}, map[cellPos]bool{}
		each := func(gs []xlsx.Given, fn func(string, cellPos)) {
			for _, g := range gs {
				for r := g.Range.R1; r <= g.Range.R2; r++ {
					for c := g.Range.C1; c <= g.Range.C2; c++ {
						fn(g.Sheet, cellPos{strings.ToLower(g.Sheet), r, c})
					}
				}
			}
		}
		each(given, func(sheet string, p cellPos) {
			if q, _, ok := opMove(op, p, sheet); ok {
				want[q] = true
			}
		})
		each(op.MoveGiven(given), func(_ string, p cellPos) { got[p] = true })
		if !reflect.DeepEqual(want, got) {
			t.Fatalf("%+v of %v: %v, and each by itself %v", op, given, op.MoveGiven(given), want)
		}
	}
}
