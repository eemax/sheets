package sheets

import (
	"archive/zip"
	"bytes"
	"fmt"
	"html"
	"io"
	"math/rand"
	"os"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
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
	return withNames(t, c.After, [][2]string{{"Deep", "SUM(Spill)"}, {"Fn", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+SUM(_xlfn.ANCHORARRAY(S!$H$2)))"},
		{"Moved", "OFFSET(S!$A$1,1,0,3,1)"}, {"Plain", "S!$C$2:$C$9"}, {"Spill", "_xlfn.ANCHORARRAY(S!$H$2)"}, {"Told", `INDIRECT("S!C2:C9")`}})
}

// withNames is w with names defined, as Excel's dialog for them does and no command.
func withNames(t testing.TB, w *Workbook, names [][2]string) *Workbook {
	t.Helper()
	raw, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	r, err := zip.NewReader(bytes.NewReader(raw), int64(len(raw)))
	if err != nil {
		t.Fatal(err)
	}
	defined := "<definedNames>"
	for _, n := range names {
		defined += `<definedName name="` + n[0] + `">` + html.EscapeString(n[1]) + "</definedName>"
	}
	var out bytes.Buffer
	z, put := zip.NewWriter(&out), false
	for _, f := range r.File {
		part, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		data, err := io.ReadAll(part)
		if err != nil {
			t.Fatal(err)
		}
		if f.Name == "xl/workbook.xml" {
			was := string(data)
			data = []byte(strings.Replace(was, "</sheets>", "</sheets>"+defined+"</definedNames>", 1))
			put = len(data) > len(was) && !strings.Contains(was, "<definedNames>")
		}
		to, err := z.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := to.Write(data); err != nil {
			t.Fatal(err)
		}
	}
	if err := z.Close(); err != nil || !put {
		t.Fatal("no names put: ", err)
	}
	named, err := Open(w.Name(), out.Bytes())
	if err != nil {
		t.Fatal(err)
	}
	return named
}

// What is typed beside dynamic arrays comes to what the full editor makes of it, whether
// the cell is in the way of one, read by one or neither, and to the file of the command line.
func TestTypedBesideArrays(t *testing.T) {
	r := rand.New(rand.NewSource(fromEnv("SEED", 1)))
	values := []string{"5", "", "text", "=A2+1", "=SUM(H2#)", "=D3*2", "=H3", "=UNIQUE(C2:C5)", "2026-01-05", "=SUM(H2:H12)",
		"=SUM(Spill)*F3", "=Deep+F3", "=SUM(Moved)*F3", "=SUM(Told)+F2", "=SUM(Plain)*F3", "=Fn(F3)", "=SUM(OFFSET(H2,0,0,3,1))+F3",
		`=SUM(INDIRECT("H2#"))+F3`, "=ISFORMULA(H2)", "=ISFORMULA(H3)", "=FORMULATEXT(H2)", "=FORMULATEXT(H3)", "=ISFORMULA(D3)",
		`=CELL("contents",H2)&F3`, "=SHEETS()+F3", "=SUM(S!Spill)+F3", "=ROWS(Spill)+F2", "=ISREF(H2#)", "=AGGREGATE(9,5,H2:H9)", "=SUBTOTAL(9,Spill)"}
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
		start := testwork.CPU()
		c, err := w.Run(Cmd("set", fmt.Sprintf("S!F%d", 3+i), "1"))
		if err != nil {
			t.Fatal(err)
		}
		least, w = min(least, testwork.CPU()-start), c.After
	}
	if least > 20*time.Millisecond { // the full editor takes some 80
		t.Errorf("a cell beside 5,000 arrays took %v at the quickest", least)
	}
}

// A name may look at cells it does not name (OFFSET, INDIRECT, a range between two names): what
// uses it gets its result with each edit all the same, beside arrays and without any.
func TestResultsByNames(t *testing.T) {
	names := [][2]string{{"Betw", "SUM(First_one:Last_one)"}, {"Deep", "SUM(Moved)+1"}, {"First_one", "S!$C$2"}, {"Last_one", "S!$C$5"},
		{"Moved", "OFFSET(S!$C$1,1,0,S!$F$1,1)"}, {"Told", `INDIRECT("S!C2:C"&S!$F$1)`}}
	asks := []string{"=SUM(Moved)*F2", "=SUM(Told)*F2", "=SUM(First_one:Last_one)*F2", "=Betw*F2", "=Deep*F2", "=SUM(S!Moved)*F2"}
	for _, arrays := range []bool{false, true} {
		w, err := New("Names.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		steps := []Command{{Words: []string{"write", "S!A1"}, Input: "a\tb\tc\n1\t2\t3\n4\t5\t6\n7\t8\t9\n10\t11\t12\n"}, Cmd("set", "S!F1", "3", "S!F2", "2")}
		if arrays {
			steps = append(steps, Cmd("set", "S!H2", "=UNIQUE(C2:C5)"))
		}
		c, err := w.Run(steps...)
		if err != nil {
			t.Fatal(err)
		}
		w = withNames(t, c.After, names)
		for i, f := range asks {
			if c, err = w.Run(Cmd("set", fmt.Sprintf("S!E%d", i+2), f)); err != nil {
				t.Fatal(err)
			}
			w = c.After
		}
		raw, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		for _, editor := range []string{"always", "never"} {
			t.Setenv("SHEETS_STREAM", editor)
			w, err := Open("Names.xlsx", raw)
			if err != nil {
				t.Fatal(err)
			}
			// What is far from them, how many they take, and what they are multiplied by.
			for _, step := range []struct {
				words []string
				want  []float64
			}{
				{[]string{"set", "S!K9", "1"}, []float64{36, 18, 60, 60, 38, 36}},
				{[]string{"set", "S!F1", "2"}, []float64{18, 6, 60, 60, 20, 18}},
				{[]string{"set", "S!F2", "10"}, []float64{90, 30, 300, 300, 100, 90}},
				{[]string{"set", "S!C3", "7"}, []float64{100, 30, 310, 310, 110, 100}},
			} {
				c, err := w.Run(Cmd(step.words...))
				if err != nil {
					t.Fatal(err)
				}
				w = c.After
				for i, want := range step.want {
					if got := w.Cell(Place{"S", i + 2, 5}); got.Number != want || got.Text == "?" {
						t.Errorf("arrays %v, editor %s, %q: %s is %v, want %v", arrays, editor, step.words, asks[i], got, want)
					}
				}
			}
		}
	}
}
