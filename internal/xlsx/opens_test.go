package xlsx

import (
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"reflect"
	"runtime"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// TestRefusesNoGoodFormula runs the rule that says what Excel cannot load
// over every formula of the repo's workbooks, those Excel itself saved among
// them, and over the folders SHEETS_FORMULAS names (split by :). Refusing a
// good formula is the worst the rule can do.
func TestRefusesNoGoodFormula(t *testing.T) {
	bad := map[string]bool{"refused.xlsx": true} // made to hold what Excel refuses
	roots := []string{"../.."}
	more := os.Getenv("SHEETS_FORMULAS")
	if more != "" {
		roots = append(roots, strings.Split(more, ":")...)
	}
	for _, root := range roots {
		files, formulas, refused := 0, 0, 0
		filepath.WalkDir(root, func(path string, d fs.DirEntry, err error) error {
			if err != nil || d.IsDir() || !strings.HasSuffix(strings.ToLower(path), ".xlsx") {
				return nil
			}
			if bad[filepath.Base(path)] || strings.HasPrefix(filepath.Base(path), "~$") || filepath.Base(filepath.Dir(path)) == "refused" {
				return nil
			}
			data, err := os.ReadFile(path)
			if err != nil {
				return nil
			}
			wb, err := ReadBytes(data)
			if err != nil {
				return nil
			}
			files++
			if rs, err := Refusals(data); err != nil {
				t.Errorf("%s: %v", path, err)
			} else {
				for _, r := range rs { // the cells', names', rules': as the file spells them
					if r.kind == "formula" {
						refused++
						t.Errorf("%s: %s", path, r)
					}
				}
			}
			for _, s := range wb.Sheets {
				for _, f := range cellFormulas(s) {
					formulas++
					if why := formula.Loadable(formula.ToFile(f.text)); why != nil {
						t.Errorf("%s: %s!%s =%s, as sheets would store it: %v", path, s.Name, f.cell, f.text, why)
					}
				}
			}
			return nil
		})
		t.Logf("%s: %d workbooks, %d formulas, %d refused", root, files, formulas, refused)
		if root == roots[0] && formulas < 3000 {
			t.Errorf("only %d formulas read", formulas)
		}
	}
}

type cellFormula struct{ cell, text string }

func cellFormulas(s *grid.Sheet) []cellFormula {
	var out []cellFormula
	if s.Used().R2 < 1 {
		return nil
	}
	s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
		if cell.Formula != "" {
			out = append(out, cellFormula{grid.CellName(r, c), cell.Formula})
		}
	})
	return out
}

// A large sheet is looked through in parts side by side: they find what one
// pass does, in its order, a row out of order between two parts included.
func TestScanInParts(t *testing.T) {
	var b strings.Builder
	b.WriteString(`<worksheet><sheetData>`)
	const rows = 60000
	for r := 1; r <= rows; r++ {
		n, f := r, "A1*2"
		if r == rows/2 || r == rows-3 {
			n = 5
		}
		if r%9999 == 0 {
			f = "ROUND(1)"
		}
		fmt.Fprintf(&b, `<row r="%d" spans="1:3"><c r="A%d"><v>1</v></c><c r="B%d" s="0"><f>%s</f><v>2</v></c><c r="C%d" t="inlineStr"><is><t>a text that takes room</t></is></c></row>`, n, n, n, f, n)
	}
	b.WriteString(`</sheetData><mergeCells count="2"><mergeCell ref="D1:E2"/><mergeCell ref="E2:F3"/></mergeCells></worksheet>`)
	if b.Len() < 5<<20 {
		t.Fatal("too small to be split")
	}
	look := func() []Refusal {
		s := &sheetScan{sheet: "S", styles: 1}
		s.scan([]byte(b.String()))
		return s.out
	}
	split := look()
	defer runtime.GOMAXPROCS(runtime.GOMAXPROCS(1))
	whole := look()
	if len(whole) < 9 || !reflect.DeepEqual(split, whole) {
		t.Errorf("in parts: %v\nwhole: %v", split, whole)
	}
}
