package xlsx

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Every formula of the test workbooks, typed as it is shown, is stored as it
// was, or as a dynamic array that gives the same: replace, scripts and agents write back what they read. SHEETS_CORPUS
// names more folders of workbooks to try.
func TestShownTypesBack(t *testing.T) {
	files, _ := filepath.Glob("testdata/*.xlsx")
	pool, _ := filepath.Glob("../fuzz/testdata/pool/*.xlsx")
	files = append(files, pool...)
	for _, dir := range filepath.SplitList(os.Getenv("SHEETS_CORPUS")) {
		more, _ := filepath.Glob(filepath.Join(dir, "*.xlsx"))
		files = append(files, more...)
	}
	plain, at, whole, apart := 0, 0, 0, 0
	for _, f := range files {
		wb, err := Read(f)
		if err != nil {
			continue
		}
		names := func(name, sheet string) (string, bool) { return wb.Defined(sheet)(name) }
		for _, s := range wb.Sheets {
			array := map[[2]int]bool{}
			for _, a := range s.Arrays {
				for r := a.R1; r <= a.R2; r++ {
					for c := a.C1; c <= a.C2; c++ {
						array[[2]int{r, c}] = true
					}
				}
			}
			s.Each(s.Used(), func(row, col int, c *grid.Cell) {
				if c.Formula == "" || array[[2]int{row, col}] {
					return
				}
				plain++
				was, text := formula.ToFile(c.Formula), engine.Shown(wb, s, row, col)
				if text != c.Formula {
					at++
				}
				typed := formula.ToFile(text)
				if !dynamicFormula(typed, s.Name, names) && withoutAt(typed) == withoutAt(was) {
					return
				}
				if !engine.ReadsOneOf(formula.TableShapes(typed), wb.Defined(s.Name)) {
					whole++
					return // it takes its ranges whole, plain or not: Excel makes it a dynamic array too
				}
				if apart++; apart <= 20 {
					t.Logf("%s %s!%s: =%s is shown as =%s, which is stored as =%s (dynamic: %v)", filepath.Base(f), s.Name, grid.CellName(row, col), was, text, typed, dynamicFormula(typed, s.Name, names))
				}
			})
		}
	}
	t.Logf("%d plain formulas of %d files, %d shown with an @, %d stored as dynamic arrays that give the same, %d not stored as they were", plain, len(files), at, whole, apart)
	if apart > 0 {
		t.Fail()
	}
}

// A formula filled down from a plain one is plain, as Excel copies it, though
// typed it would be a dynamic array.
func TestFilledStaysPlain(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "1", "A2": "2", "B1": "=SUMPRODUCT(ABS(A1:A2))", "C1": "=A1:A2*2"}, "")
	bothEditors(t, func(t *testing.T) {
		out := editedBy(t, data, func(e fixEditor) error {
			l := e.(interface {
				SetLike(sheet string, row, col, from int, v input.Value) error
			})
			if err := l.SetLike("S", 2, 2, 1, input.Parse("=SUMPRODUCT(ABS(A2:A3))", false)); err != nil {
				return err
			}
			return l.SetLike("S", 2, 3, 1, input.Parse("=A2:A3*2", false))
		})
		part, err := readPart(out, "S")
		must(t, err)
		if s := string(part); strings.Contains(s, `t="array"`) || !strings.Contains(s, "SUMPRODUCT(ABS(A2:A3))") || !strings.Contains(s, "A2:A3*2") {
			t.Errorf("not filled down as plain formulas: %s", s)
		}
	})
}
