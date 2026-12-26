package engine_test

import (
	"io/fs"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// The calculator's grammar is narrower than Excel's. Account for every
// admitted formula it cannot parse rather than refusing one on that ground.
func TestAdmissionCorpus(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	books, checked, tables, spans, symbols := 0, 0, 0, 0, 0
	check := func(src, f string) {
		if f == "" || formula.Loadable(formula.ToFile(f)) != nil {
			return
		}
		checked++
		if _, err := engine.Parse(f); err != nil {
			// The workbook resolves structured references before calculation.
			if shapes := formula.TableShapes(f); shapes != f {
				if _, err := engine.Parse(shapes); err == nil {
					tables++
					return
				}
			}
			switch f {
			case "SUM(Jan:Mar!A1)", "SUM(Low:Q2!A1)": // 3-D references
				spans++
			case "§", "A1§", "A1§+1", "A1€": // Excel names beyond the calculator's alphabet
				symbols++
			default:
				t.Errorf("%s: admitted =%s but the parser says %v", src, f, err)
			}
		}
	}
	err := filepath.WalkDir("../..", func(file string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if !strings.HasSuffix(file, ".xlsx") || d.Name() == "refused.xlsx" || filepath.Base(filepath.Dir(file)) == "refused" {
			return nil
		}
		data, err := os.ReadFile(file)
		if err != nil {
			return err
		}
		wb, err := xlsx.ReadBytes(data)
		if err != nil {
			return nil
		}
		books++
		for _, s := range wb.Sheets {
			if s.Used().R2 > 0 {
				s.Each(s.Used(), func(r, c int, v *grid.Cell) { check(d.Name(), v.Formula) })
			}
		}
		for _, n := range wb.Names {
			check(d.Name()+"-name", formula.FromFile(n.Ref))
		}
		rules, err := xlsx.Unpack(data).RuleFormulas()
		if err != nil {
			return err
		}
		for _, r := range rules {
			check(d.Name()+"-rule", r.Formula)
		}
		return nil
	})
	if err != nil {
		t.Fatal(err)
	}
	b, err := os.ReadFile("../formula/testdata/excel_loads.txt")
	if err != nil {
		t.Fatal(err)
	}
	for line := range strings.SplitSeq(string(b), "\n") {
		if f, ok := strings.CutPrefix(line, "kept\t"); ok {
			check("kept", formula.FromFile(formula.ToFile(f)))
		}
	}
	files, err := filepath.Glob("testdata/excel/*.txt")
	if err != nil {
		t.Fatal(err)
	}
	for _, file := range files {
		if filepath.Base(file) == "known.txt" {
			continue
		}
		b, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		a, err := excel.ParseAnswers(file, b)
		if err != nil {
			t.Fatal(err)
		}
		for _, c := range a.Cases {
			check(file, formula.FromFile(formula.ToFile(c.Formula)))
		}
	}
	if books < 200 || checked < 20000 {
		t.Errorf("only %d books, %d formulas", books, checked)
	}
	t.Logf("%d books, %d formulas, %d structured and %d 3-D references, %d names with symbols", books, checked, tables, spans, symbols)
}
