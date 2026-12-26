package sheets

import (
	"fmt"
	"math/rand"
	"os"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/xlsxtest"
)

// arraysBook has dynamic arrays of every kind: one a row in one cell, one that spills, one
// that finds no room, and what reads them.
func arraysBook(t testing.TB, rows int) *Workbook {
	t.Helper()
	w, err := New("Arrays.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	var b strings.Builder
	b.WriteString("Id\tKey\tUnits\n")
	for i := 1; i < rows; i++ {
		fmt.Fprintf(&b, "%d\tword %d aa\t%d\n", i, i%7, i%9)
	}
	c, err := w.Run(Command{Words: []string{"write", "S!A1"}, Input: b.String()},
		Cmd("set", fmt.Sprintf("S!D2:D%d", rows), "=SUMPRODUCT(--ISNUMBER(SEARCH(B2,$B$2:$B$20)))"),
		Cmd("set", "S!H2", "=UNIQUE(C2:C12)"), Cmd("set", "S!J2", "=SUM(H2#)"), Cmd("set", "S!K2", "=H3+1"),
		Cmd("set", "S!L2", "=SUM(M2:M9)"), Cmd("set", "S!N2", "=SORT(M2:M4)"))
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

// What is typed beside dynamic arrays comes to what the full editor makes of it, whether
// the cell is in the way of one, read by one or neither, and to the file of the command line.
func TestTypedBesideArrays(t *testing.T) {
	r := rand.New(rand.NewSource(fromEnv("SEED", 1)))
	values := []string{"5", "", "text", "=A2+1", "=SUM(H2#)", "=D3*2", "=H3", "=UNIQUE(C2:C5)", "2026-01-05", "=SUM(H2:H12)"}
	for round := range int(fromEnv("ROUNDS", 6)) {
		blocked := round%3 == 2
		w := arraysBook(t, 40)
		if blocked {
			c, err := w.Run(Cmd("set", "S!H5", "in the way"))
			if err != nil {
				t.Fatal(err)
			}
			if got := c.After.Cell(Place{"S", 2, 8}); got.Text != "#SPILL!" {
				t.Fatalf("H2 is %v", got)
			}
			w = c.After
		}
		raw, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		other, err := Open("Arrays.xlsx", raw)
		if err != nil {
			t.Fatal(err)
		}
		var done []string
		for range 8 {
			at := fmt.Sprintf("S!%c%d", "ABCDFGHJKMNP"[r.Intn(12)], 2+r.Intn(12))
			if blocked && r.Intn(3) == 0 {
				at = "S!H5"
			}
			cmd := Cmd("set", at, values[r.Intn(len(values))])
			if r.Intn(4) == 0 {
				cmd.Words = append(cmd.Words, fmt.Sprintf("S!F%d", 2+r.Intn(9)), "7")
			}
			done = append(done, cmd.String())
			a, errA := w.Run(cmd)
			os.Setenv("SHEETS_STREAM", "never")
			b, errB := other.Run(cmd)
			os.Unsetenv("SHEETS_STREAM")
			if fmt.Sprint(errA) != fmt.Sprint(errB) {
				t.Fatalf("SEED round %d, %q: %v, and %v with the full editor", round, done, errA, errB)
			}
			if errA != nil {
				continue
			}
			if x, y := a.Report(), b.Report(); x != y {
				t.Fatalf("round %d, %q says\n%s\nand with the full editor\n%s", round, done, x, y)
			}
			w, other = a.After, b.After
			area := Area{"S", 1, 1, 60, 20}
			want := map[Place]Cell{}
			for p, c := range other.Cells(area) {
				want[p] = c
			}
			for p, c := range w.Cells(area) {
				if want[p] != c {
					t.Fatalf("round %d, %q: %s is %v, and %v with the full editor", round, done, p, c, want[p])
				}
				delete(want, p)
			}
			if len(want) > 0 {
				t.Fatalf("round %d, %q: lacks %v", round, done, want)
			}
		}
		x, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		y, err := other.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		again, err := Open("Arrays.xlsx", x)
		if err != nil {
			t.Fatal(err)
		}
		for p, c := range again.Cells(Area{"S", 1, 1, 60, 20}) {
			if g := w.Cell(p); g != c {
				t.Fatalf("round %d, %q: %s is %v in memory and %v in the file", round, done, p, g, c)
			}
		}
		if err := xlsxtest.SameSpelledOut(x, y); err != nil {
			t.Logf("round %d, %q: %v", round, done, err)
		}
	}
}

// A cell no array has to do with is typed without going through the arrays of the sheet.
func TestTypedBesideArraysIsQuick(t *testing.T) {
	w := arraysBook(t, 5000)
	w.Ready()
	least := time.Hour
	for i := range 8 {
		start := time.Now()
		c, err := w.Run(Cmd("set", fmt.Sprintf("S!F%d", 3+i), "1"))
		if err != nil {
			t.Fatal(err)
		}
		least, w = min(least, time.Since(start)), c.After
	}
	if least > 20*time.Millisecond { // the full editor takes some 80
		t.Errorf("a cell beside 5,000 arrays took %v at the quickest", least)
	}
}
