package sheets

import (
	"bytes"
	"context"
	"fmt"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
)

// unsettled is a file as another program writes one: rows of data, a formula to each with
// no result, and with arrays a dynamic one that lacks its results too.
func unsettled(t testing.TB, rows int, form string, arrays bool) []byte {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for i := 1; i <= rows; i++ {
		must := func(err error) {
			if err != nil {
				t.Fatal(err)
			}
		}
		must(f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", i), &[]any{i, fmt.Sprintf("word %d aa", i%500), i % 97}))
		must(f.SetCellFormula("Sheet1", fmt.Sprintf("D%d", i), fmt.Sprintf(form, i)))
	}
	if arrays {
		kind, ref := excelize.STCellFormulaTypeArray, "F1:F3"
		if err := f.SetCellFormula("Sheet1", "F1", "A1:A3*2", excelize.FormulaOpts{Type: &kind, Ref: &ref}); err != nil {
			t.Fatal(err)
		}
	}
	b, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	return b.Bytes()
}

func openRaw(t testing.TB, raw []byte) *Workbook {
	t.Helper()
	w, err := Open("Made.xlsx", raw)
	if err != nil {
		t.Fatal(err)
	}
	return w
}

// Settle gives the results that any first change would have left, changes no more than that,
// and is the workbook itself where nothing is missing.
func TestSettle(t *testing.T) {
	for _, arrays := range []bool{false, true} {
		t.Run(fmt.Sprintf("arrays=%v", arrays), func(t *testing.T) {
			raw := unsettled(t, 30, "A%d*2", arrays)
			w := openRaw(t, raw)
			s, err := w.Settle()
			if err != nil {
				t.Fatal(err)
			}
			if s == w {
				t.Fatal("nothing was settled")
			}
			c, err := openRaw(t, raw).Run(Cmd("set", "Sheet1!K40", "1"))
			if err != nil {
				t.Fatal(err)
			}
			area := Area{"Sheet1", 1, 1, 30, 8}
			b, err := s.Bytes()
			if err != nil {
				t.Fatal(err)
			}
			for name, other := range map[string]*Workbook{"a Run": c.After, "its file": openRaw(t, b)} {
				want := map[Place]Cell{}
				for p, c := range other.Cells(area) {
					want[p] = c
				}
				n := 0
				for p, c := range s.Cells(area) {
					if n++; want[p] != c || c.Unknown {
						t.Fatalf("%s is %v, and %v by %s", p, c, want[p], name)
					}
				}
				if n != len(want) {
					t.Fatalf("%d cells, and %d by %s", n, len(want), name)
				}
			}
			if got := s.Cell(Place{"Sheet1", 7, 4}); got.Number != 14 {
				t.Fatalf("D7 is %v", got)
			}
			if again, err := s.Settle(); err != nil || again != s {
				t.Fatalf("settled once more: %v, %v", again != s, err)
			}
			if again, err := openRaw(t, b).Settle(); err != nil || again == nil {
				t.Fatal(err)
			}
			if now, err := w.Bytes(); err != nil || !bytes.Equal(now, raw) {
				t.Fatalf("the workbook before is another: %v", err)
			}
		})
	}
	w := costsOfSettle(t)
	if s, err := w.Settle(); err != nil || s != w {
		t.Fatalf("a workbook that lacks nothing: %v, %v", s != w, err)
	}
	csv, err := Open("a.csv", []byte("a,b\n1,2\n"))
	if err != nil {
		t.Fatal(err)
	}
	if s, err := csv.Settle(); err != nil || s != csv {
		t.Fatalf("a CSV file: %v, %v", s != csv, err)
	}
}

func costsOfSettle(t testing.TB) *Workbook {
	w, err := New("Costs.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Cmd("set", "Costs!A1", "4", "Costs!B1", "=A1*2"))
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

// What Settle, or check --fix, had no time for is unknown at once for who asks after it,
// and is worked out when time is given for it again.
func TestSettleLeavesOutForGood(t *testing.T) {
	const rows = 6000
	raw := unsettled(t, rows, "SUMPRODUCT(--ISNUMBER(SEARCH(B%d,$B$1:$B$6000)))", false)
	short := WithTime(context.Background(), 50*time.Millisecond)
	for name, settle := range map[string]func(w *Workbook) (*Workbook, error){
		"Settle": (*Workbook).Settle,
		"check --fix": func(w *Workbook) (*Workbook, error) {
			c, err := w.Run(Cmd("check", "--fix"))
			if err != nil {
				return nil, err
			}
			return c.After, nil
		},
	} {
		t.Run(name, func(t *testing.T) {
			w := openRaw(t, raw)
			s, err := Within(short, func() (*Workbook, error) { return settle(w) })
			if err != nil {
				t.Fatal(err)
			}
			look := func() (unknown int) {
				for _, c := range s.Cells(Area{"Sheet1", 1, 4, rows, 4}) {
					if c.Unknown {
						unknown++
					}
				}
				return unknown
			}
			// All of them take tens of seconds, and the tests stretch every limit but one given.
			ctx, stop := context.WithTimeout(context.Background(), 10*time.Second)
			defer stop()
			n, err := Within(ctx, func() (int, error) { return look(), nil })
			if err != nil {
				t.Fatalf("a plain look began on them anew: %v", err)
			}
			if n == 0 {
				t.Skip("this machine worked them all out")
			}
			if again, err := s.Settle(); err != nil || again != s {
				t.Fatalf("settled once more with no time given: %v, %v", again != s, err)
			}
			more, err := Within(WithTime(context.Background(), 2*time.Second), s.Settle)
			if err != nil {
				t.Fatal(err)
			}
			s = more
			if m, err := Within(ctx, func() (int, error) { return look(), nil }); err != nil || m >= n {
				t.Fatalf("%d were unknown, and with more time %d (%v)", n, m, err)
			}
		})
	}
}

// Where no result can be had, nothing is settled: the workbook is itself, however often it is
// asked, and says why.
func TestSettleGainsNothing(t *testing.T) {
	for _, f := range []string{`CUBEVALUE("x","y")+A%d`, `CUBEMEMBER("x","y")&A%d`} {
		w := openRaw(t, unsettled(t, 20, f, false))
		for range 2 {
			if s, err := w.Settle(); err != nil || s != w {
				t.Fatalf("%s: %v, %v", f, s != w, err)
			}
		}
	}
}
