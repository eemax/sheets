package cli

import (
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/lint"
)

// TestBroughtLint brings every sheet of the test workbooks into another, with
// the command: lint has to find there what it finds on the sheet at home.
func TestBroughtLint(t *testing.T) {
	files, _ := filepath.Glob(filepath.Join("..", "xlsx", "testdata", "*.xlsx"))
	more, _ := filepath.Glob(filepath.Join("..", "xlsx", "testdata", "bring", "*.xlsx"))
	files = append(more, files...)
	t.Setenv("SHEETS_UNDO", "off")
	target := mustRead(t, "../xlsx/testdata/museum.xlsx")
	tried := 0
	for i, file := range files {
		if raceSlow > 1 && i%12 != 0 {
			continue
		}
		from, err := book.Open(file)
		if err != nil {
			continue
		}
		at := func(wb *grid.Workbook, sheet string) (out []string) {
			for _, f := range lint.Check(wb, lint.Options{}) {
				if f.Sheet == sheet {
					out = append(out, f.Rule+" "+strings.Join(f.Cells, " "))
				}
			}
			return out
		}
		for _, s := range from.Sheets {
			p := filepath.Join(t.TempDir(), "book.xlsx")
			writeText(t, p, string(target))
			said, code := runCLI("", "sheet", "copy", p, s.Name, "Brought", "--from", file)
			if code != 0 {
				t.Logf("%s, %s: %s", filepath.Base(file), s.Name, said)
				continue
			}
			tried++
			to, err := book.Open(p)
			if err != nil {
				t.Errorf("%s, %s: %v", filepath.Base(file), s.Name, err)
				continue
			}
			was, now := at(from, s.Name), at(to, "Brought")
			for _, f := range now {
				// What is not known stands there as #N/A, and what reads it says so.
				if !slices.Contains(was, f) && !stoodThere(f, was) && !(strings.HasPrefix(f, "error-value") && strings.Contains(said, "#N/A stands there")) {
					t.Errorf("%s, %s: lint finds %s (%s)", filepath.Base(file), s.Name, f, said)
				}
			}
		}
	}
	if raceSlow == 1 && tried < 100 {
		t.Errorf("%d sheets brought", tried)
	}
}

// stoodThere: a formula of a sheet that is missing came as its error, and the cells were
// errors where they came from, too.
func stoodThere(finding string, was []string) bool {
	rule, cells, _ := strings.Cut(finding, " ")
	return rule == "error-value" && !slices.ContainsFunc(strings.Fields(cells), func(c string) bool {
		return !slices.ContainsFunc(was, func(w string) bool {
			f := strings.Fields(w)
			return (f[0] == "missing-sheet" || f[0] == "error-value") && slices.Contains(f[1:], c)
		})
	})
}
