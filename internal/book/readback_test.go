package book

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/testwork"
)

// A trailing empty field is a column already. Filling it is safe,
// inserting a column before it is not, even if the last value stays put.
func TestUncertainCSVWidth(t *testing.T) {
	const text = "Stock\nItem;Qty;\n"
	file := filepath.Join(t.TempDir(), "stock.csv")
	for _, insert := range []bool{false, true} {
		if err := os.WriteFile(file, []byte(text), 0o644); err != nil {
			t.Fatal(err)
		}
		ed, err := Edit(file, false)
		if err != nil {
			t.Fatal(err)
		}
		if insert {
			err = ed.InsertCols("stock", 3, 1)
		} else {
			err = ed.Set("stock", 2, 3, input.Parse("Colour", false))
		}
		if err != nil {
			ed.Close()
			t.Fatal(err)
		}
		err = ed.Save(false)
		ed.Close()
		got, readErr := os.ReadFile(file)
		if readErr != nil {
			t.Fatal(readErr)
		}
		if insert {
			if err == nil || !strings.Contains(err.Error(), "cannot add a column") || string(got) != text {
				t.Errorf("insert: %q (%v)", got, err)
			}
		} else if err != nil || string(got) != "Stock\nItem;Qty;Colour\n" {
			t.Errorf("fill: %q (%v)", got, err)
		}
	}
}

// One edit of a CSV file changes nothing of how the rest is read by who knows nothing of it:
// made-up files of every kind get a cell, a row or a column more or less, and every value is
// where it was, and what it was. The edited cell is what it was given. An edit that could not
// have that is refused, and leaves the file.
func TestCSVReadsAsEdited(t *testing.T) {
	t.Parallel()
	seed, rounds := int64(1), testwork.Size(6000, 1200)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	if s := os.Getenv("ROUNDS"); s != "" {
		rounds, _ = strconv.Atoi(s)
	}
	dir, refused, why := t.TempDir(), 0, map[string]int{}
	for i := range rounds {
		rnd := rand.New(rand.NewSource(seed + int64(i)))
		comma := rnd.Intn(2) == 0
		text := ofKinds(rnd, comma)
		path := filepath.Join(dir, fmt.Sprintf("f%d.csv", i%50))
		if err := os.WriteFile(path, []byte(text), 0o644); err != nil {
			t.Fatal(err)
		}
		was, err := Open(path)
		if err != nil {
			t.Fatal(err)
		}
		cells := map[[2]int]string{}
		s := was.Sheets[0]
		s.Each(s.Used(), func(r, c int, x *grid.Cell) { cells[[2]int{r, c}] = said(was, x) })
		ed, err := Edit(path, false)
		if err != nil {
			t.Fatal(err)
		}
		u := s.Used()
		did := ""
		if u.Empty() {
			ed.Close()
			continue
		}
		sheet := s.Name
		row, col := 1+rnd.Intn(u.R2+1), 1+rnd.Intn(u.C2+1)
		switch rnd.Intn(5) {
		case 0:
			did, err = fmt.Sprint("without row ", row), ed.DeleteRows(sheet, row, row)
			cells = moved(cells, func(r, c int) (int, int, bool) { return r - b2i(r > row), c, r != row })
		case 1:
			did, err = fmt.Sprint("without column ", col), ed.DeleteCols(sheet, col, col)
			cells = moved(cells, func(r, c int) (int, int, bool) { return r, c - b2i(c > col), c != col })
		case 2:
			did, err = fmt.Sprint("a column at ", col), ed.InsertCols(sheet, col, 1)
			cells = moved(cells, func(r, c int) (int, int, bool) { return r, c + b2i(c >= col), true })
		default:
			typed := []string{"1.123", "5", "2.5", "1234.5", "1,234", "text", "a;b", "a,b", "2026-03-01 15:07", "2026-03-01", "15:07:30.25", "36:30", "12.5%", "", "TRUE", "3,5", "'3,5", "'tis", "1850-05-05", "$1.50", "0.123456789012345", "1e-7", "'12", "say \"x\"", "1.500", "x\ny"}
			v := typed[rnd.Intn(len(typed))]
			x := input.Parse(v, false)
			did, err = fmt.Sprintf("%s=%q", grid.CellName(row, col), v), ed.Set(sheet, row, col, x)
			delete(cells, [2]int{row, col})
			if !x.IsEmpty() {
				cells[[2]int{row, col}] = said(&grid.Workbook{Formats: []grid.Format{x.Fmt}}, &grid.Cell{Kind: x.Kind, Num: x.Num, Bool: x.Bool, Text: x.Text})
			}
		}
		if err == nil {
			err = ed.Save(false)
		}
		ed.Close()
		data, _ := os.ReadFile(path)
		if err != nil {
			refused++
			_, short, _ := strings.Cut(err.Error(), ": ")
			why[short[:min(len(short), 60)]]++
			if string(data) != text {
				t.Fatalf("seed %d: refused (%v), and the file changed", seed+int64(i), err)
			}
			continue
		}
		now, err := OpenBytes("x.csv", data)
		if err != nil {
			t.Fatal(err)
		}
		s, got := now.Sheets[0], map[[2]int]string{}
		s.Each(s.Used(), func(r, c int, x *grid.Cell) { got[[2]int{r, c}] = said(now, x) })
		for at, want := range cells {
			if got[at] != want {
				t.Fatalf("seed %d: %q %s is %q: %s was %s, and reads as %s", seed+int64(i), text, did, data, grid.CellName(at[0], at[1]), want, got[at])
			}
			delete(got, at)
		}
		for at, x := range got {
			t.Fatalf("seed %d: %q %s is %q: %s was empty, and reads as %s", seed+int64(i), text, did, data, grid.CellName(at[0], at[1]), x)
		}
	}
	t.Logf("%d of %d refused: %v", refused, rounds, why)
	if refused > rounds/10 {
		t.Errorf("%d of %d edits are refused: %v", refused, rounds, why)
	}
}

func b2i(b bool) int {
	if b {
		return 1
	}
	return 0
}

func moved(cells map[[2]int]string, to func(r, c int) (int, int, bool)) map[[2]int]string {
	out := map[[2]int]string{}
	for at, x := range cells {
		if r, c, ok := to(at[0], at[1]); ok {
			out[[2]int{r, c}] = x
		}
	}
	return out
}

// said is a value with its kind, every digit and what its format makes of it: a date, a time.
func said(wb *grid.Workbook, c *grid.Cell) string {
	switch c.Kind {
	case grid.Number:
		if f := wb.FormatOf(c); f.Kind.IsTemporal() {
			return fmt.Sprintf("date %.10f", c.Num)
		}
		return "number " + strconv.FormatFloat(c.Num, 'g', -1, 64)
	case grid.Bool:
		return fmt.Sprint("bool ", c.Bool)
	}
	return c.Kind.String() + " " + c.Text
}

// ofKinds is a file whose columns each hold one kind of thing, as real ones do, written with a
// decimal comma or a point.
func ofKinds(rnd *rand.Rand, comma bool) string {
	sep := []string{";", ";", ",", "\t", "|"}[rnd.Intn(5)]
	if comma {
		sep = ";"
	}
	num := func(whole, frac string, thousands bool) string {
		dot, group := ".", ","
		if comma {
			dot, group = ",", "."
		}
		if thousands {
			whole += group + "250"
		}
		if frac != "" {
			whole += dot + frac
		}
		if strings.Contains(whole, sep) {
			return `"` + whole + `"`
		}
		return whole
	}
	digits := func(n int) string { return strconv.Itoa(1 + rnd.Intn([]int{9, 99, 999}[n-1])) }
	kinds := []func() string{
		func() string { return num(digits(2), []string{"25", "5", "750"}[rnd.Intn(3)], false) },
		func() string { return num(digits(2), []string{"345", "123", "321"}[rnd.Intn(3)], false) },
		func() string { return num(digits(1), "", true) },
		func() string { return num(digits(2), "5", false) + "%" },
		func() string { return digits(2) + "%" },
		func() string { return "€" + num(digits(3), "50", false) },
		func() string { return digits(3) },
		func() string { return fmt.Sprintf("2026-%02d-%02d", 1+rnd.Intn(12), 1+rnd.Intn(28)) },
		func() string { return fmt.Sprintf("2026-01-%02d %02d:30", 1+rnd.Intn(28), rnd.Intn(24)) },
		func() string { return fmt.Sprintf("%d:15", rnd.Intn(40)) },
		func() string {
			return []string{"red", "blue", `"a, b"`, `"x; y"`, `"Blue" chair`, "", "007", "Åsa"}[rnd.Intn(8)]
		},
		func() string { return []string{"TRUE", "FALSE", ""}[rnd.Intn(3)] },
	}
	cols := make([]func() string, 1+rnd.Intn(4))
	var b strings.Builder
	nl := []string{"\n", "\n", "\r\n", "\r"}[rnd.Intn(4)]
	head := rnd.Intn(5) > 0
	for c := range cols {
		cols[c] = kinds[rnd.Intn(len(kinds))]
		if head {
			if c > 0 {
				b.WriteString(sep)
			}
			b.WriteString([]string{"Key", "Amount", "Rate", "Day"}[c])
		}
	}
	if head {
		b.WriteString(nl)
	}
	for range 1 + rnd.Intn(5) {
		for c, make := range cols {
			if c > 0 {
				b.WriteString(sep)
			}
			b.WriteString(make())
		}
		b.WriteString(nl)
	}
	return b.String()
}
