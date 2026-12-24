package engine

import (
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

// What desktop Excel computes where a name of LET or LAMBDA reads as a column or
// a cell too (formula/testdata/let_names.txt).
func TestLetNamesValues(t *testing.T) {
	b, _ := readExcel(t)
	text, err := os.ReadFile("../formula/testdata/let_names.txt")
	if err != nil {
		t.Fatal(err)
	}
	n := 0
	for _, l := range strings.Split(string(text), "\n") {
		f := strings.Split(l, "\t")
		if len(f) != 4 || strings.HasPrefix(l, "#") || f[3] == "" {
			continue
		}
		n++
		for _, held := range []string{f[1][1:], formula.FromFile(f[3]), formula.FromFile(formula.ToFile(f[1][1:]))} {
			e := New(asked{b, held})
			got := inWords(e.Compute("T", 5, 30))
			if arr, ok := e.ArrayOf("T", 5, 30); ok && len(arr.V) > 1 {
				var parts []string
				for _, x := range arr.V {
					parts = append(parts, inWords(x))
				}
				got = "{" + strings.Join(parts, ";") + "}"
			}
			if got != f[2] {
				t.Errorf("%s gives %s, Excel %s", held, got, f[2])
			}
		}
	}
	if n != 19 {
		t.Errorf("%d answers", n)
	}
}

// asked has a formula in T!AD5, a dynamic array.
type asked struct {
	*excelBook
	text string
}

func (a asked) Cell(sheet string, row, col int) (Value, string) {
	if sheet == "T" && row == 5 && col == 30 {
		return Value{}, a.text
	}
	return a.excelBook.Cell(sheet, row, col)
}

func (a asked) ArrayAt(sheet string, row, col int) (int, int, Area, bool) {
	return row, col, Area{row, col, row + 9, col}, sheet == "T"
}
