package xlsx

import (
	"fmt"
	"os"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Check what each cell reads in the saved file, not just where the editor
// says the validation stands. Each formula is written for the first area.
func checkValidationCells(t *testing.T, file, where string, want func(row, col int) string) {
	t.Helper()
	data, err := os.ReadFile(file)
	must(t, err)
	features, err := Features(data)
	must(t, err)
	got := map[string]string{}
	all := rng(where)
	for _, f := range features {
		if f.Kind != FeatureValidation || f.Sheet != "Data" {
			continue
		}
		areas := sqrefRanges(f.Where)
		for _, r := range areas {
			x := r.Intersect(all)
			if x.Empty() {
				continue
			}
			for row := x.R1; row <= x.R2; row++ {
				for col := x.C1; col <= x.C2; col++ {
					got[grid.CellName(row, col)] += formula.Shift(f.Rule, row-areas[0].R1, col-areas[0].C1)
				}
			}
		}
	}
	for row := all.R1; row <= all.R2; row++ {
		for col := all.C1; col <= all.C2; col++ {
			cell := grid.CellName(row, col)
			if w := want(row, col); got[cell] != w {
				t.Errorf("%s reads %q, want %q", cell, got[cell], w)
			}
		}
	}
}

func TestValidationCut(t *testing.T) {
	for _, how := range []string{"clear", "replace", "copy", "formats", "move out", "move in", "fill"} {
		t.Run(how, func(t *testing.T) {
			file := writeBook(t, [][]string{{"Units"}, {"2", "", "1", "2"}, {"7"}})
			change(t, file, func(e *Editor) {
				_, err := e.Validate("Data", rng("C3:E7"), ValidationRule{Words: []string{"number", "between", "=$A3", "and", "=IF(C$2<8,9,10)"}})
				must(t, err)
				_, err = e.Validate("Data", rng("H8:I9"), ValidationRule{Words: []string{"list", "red,blue"}})
				must(t, err)
			})
			cut := rng("C3:D4")
			change(t, file, func(e *Editor) {
				var err error
				switch how {
				case "clear":
					_, err = e.ClearValidation("Data", &cut)
				case "replace":
					_, err = e.Validate("Data", cut, ValidationRule{Words: []string{"list", "red,blue"}})
				case "copy", "formats":
					_, err = e.CopyRange("Data", rng("H8:I9"), "Data", cut, CopyOptions{Formats: how == "formats"})
				case "move out":
					_, err = e.MoveRange("Data", cut, "Data", rng("J3"))
				case "move in":
					_, err = e.MoveRange("Data", rng("H8:I9"), "Data", cut)
				case "fill":
					_, err = e.Fill("Data", rng("C2:D2"), FillOptions{Count: 3})
				}
				must(t, err)
			})
			checkValidationCells(t, file, "C3:E7", func(row, col int) string {
				if cut.Contains(row, col) {
					if how == "clear" || how == "move out" || how == "fill" {
						return ""
					}
					return `"red,blue"`
				}
				return fmt.Sprintf("between|$A%d|IF(%s$2<8,9,10)", row, grid.ColName(col))
			})
		})
	}
}

func TestValidationCutTwice(t *testing.T) {
	file := writeBook(t, [][]string{{"Units"}, {"2"}, {"7"}})
	change(t, file, func(e *Editor) {
		_, err := e.Validate("Data", rng("C3:F8"), ValidationRule{Words: []string{"formula", `=C3<>"C3"`}})
		must(t, err)
		for _, where := range []string{"D3:E8", "C3:C8", "F3:F5"} {
			cut := rng(where)
			_, err := e.ClearValidation("Data", &cut)
			must(t, err)
		}
		v, err := e.Validations("Data")
		must(t, err)
		if len(v) != 1 || v[0].Range != "F6:F8" || v[0].Rule != `formula =F6<>"C3"` {
			t.Fatalf("in session: %+v", v)
		}
	})
	checkValidationCells(t, file, "C3:F8", func(row, col int) string {
		if row < 6 || col < 6 {
			return ""
		}
		return fmt.Sprintf(`F%d<>"C3"`, row)
	})
}

func TestValidationCopyLeavesOwn(t *testing.T) {
	file := writeBook(t, [][]string{{"Units"}, {"2"}, {"7"}})
	change(t, file, func(e *Editor) {
		_, err := e.Validate("Data", rng("B2:B4"), ValidationRule{Words: []string{"formula", `=AND($A2<9,B2<>"A2")`}})
		must(t, err)
		_, err = e.Validate("Data", rng("D5:D6"), ValidationRule{Words: []string{"whole", ">", "0"}})
		must(t, err)
		_, err = e.CopyRange("Data", rng("B2:B4"), "Data", rng("D5:D10"), CopyOptions{Rules: true})
		must(t, err)
	})
	checkValidationCells(t, file, "D5:D10", func(row, col int) string {
		if row < 7 {
			return "greaterThan|0"
		}
		return fmt.Sprintf(`AND($A%d<9,D%d<>"A2")`, row, row)
	})
}

// Two rules can say the same thing at their own first cell, and still
// disagree if put into one element.
func TestValidationCopySameText(t *testing.T) {
	file := writeBook(t, [][]string{{"Units"}, {"2"}, {"7"}})
	change(t, file, func(e *Editor) {
		_, err := e.Validate("Data", rng("C2:C3"), ValidationRule{Words: []string{"formula", "=ISNUMBER($A2)"}})
		must(t, err)
		_, err = e.Validate("Data", rng("D2:D4"), ValidationRule{Words: []string{"formula", "=ISNUMBER($A5)"}})
		must(t, err)
		_, err = e.CopyRange("Data", rng("C2:C3"), "Data", rng("D5"), CopyOptions{Rules: true})
		must(t, err)
	})
	checkValidationCells(t, file, "D2:D6", func(row, col int) string {
		if row < 5 {
			row += 3
		}
		return fmt.Sprintf("ISNUMBER($A%d)", row)
	})
}

func TestValidationCutOffSheet(t *testing.T) {
	file := writeBook(t, [][]string{{"Units"}, {"2"}})
	change(t, file, func(e *Editor) {
		_, err := e.Validate("Data", rng("B2:B4"), ValidationRule{Words: []string{"formula", "=ISNUMBER(A1048576)"}})
		must(t, err)
		cut := rng("B2")
		if _, err := e.ClearValidation("Data", &cut); err == nil {
			t.Error("allowed a cut that leaves a broken formula")
		}
	})
}

// A cut keeps reading the same cells. The piece put down beside what
// remains can have identical text without being its continuation.
func TestConditionalCutSameText(t *testing.T) {
	file := writeBook(t, [][]string{{"Units"}, {"2"}, {"7"}})
	change(t, file, func(e *Editor) {
		e.condsOf("Data").blocks = [][]byte{[]byte(`<conditionalFormatting sqref="B2:E3"><cfRule type="expression" priority="1"><formula>$A2&gt;0</formula></cfRule></conditionalFormatting>`)}
	})
	change(t, file, func(e *Editor) {
		_, err := e.MoveRange("Data", rng("B2:C3"), "Data", rng("D4"))
		must(t, err)
	})
	data, err := os.ReadFile(file)
	must(t, err)
	held, _ := rulesHeld(t, data)
	for row := 2; row <= 5; row++ {
		for col := 4; col <= 5; col++ {
			c := held[[2]int{row, col}]
			want := fmt.Sprintf("expression|$A%d>0", 2+row%2)
			if len(c) != 1 || c[0] != want {
				t.Errorf("%s reads %q, want %q", grid.CellName(row, col), c, want)
			}
		}
	}
}
