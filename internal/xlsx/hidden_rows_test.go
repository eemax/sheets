package xlsx

import (
	"os"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/style"
	"github.com/eemax/sheets/scripts/oracle/excel"
)

// filteredBook is a workbook desktop Excel saved: sheets where rows are
// hidden by a filter, by a table's, and by hand under filter buttons.
func filteredBook(t *testing.T) []byte {
	t.Helper()
	b, err := os.ReadFile("../cli/testdata/excel-edits/books/filtered.xlsx")
	must(t, err)
	return b
}

func sums(t *testing.T, data []byte) map[string]string {
	t.Helper()
	b, err := excel.ReadBook(data)
	must(t, err)
	out := map[string]string{}
	for at, c := range b.Sheet("Sums").Cells {
		out[grid.CellName(at[0], at[1])] = c.V.String()
	}
	return out
}

// rowEditor is what both editors do with rows.
type rowEditor interface {
	InsertRows(sheet string, at, n int) error
	DeleteRows(sheet string, from, to int) error
	View(sheet string, o ViewOptions) error
}

// Excel's own file is right as it stands, and check says so.
func TestFilteredFileAgrees(t *testing.T) {
	bothEditors(t, func(t *testing.T) {
		if res := checkData(t, "a.xlsx", filteredBook(t)); len(res.Differ) > 0 || len(res.Changes) > 0 {
			t.Errorf("differ %+v, changes %+v", res.Differ, res.Changes)
		}
	})
}

// Rows put in or taken out carry the hidden ones along; when the filter's
// header goes, so does the filter, and the rows it hid show.
func TestHiddenRowsMove(t *testing.T) {
	data := filteredBook(t)
	bothEditors(t, func(t *testing.T) {
		for _, c := range []struct {
			name string
			edit func(e fixEditor) error
			want string // SUBTOTAL(9) and AGGREGATE(9,5) over the block, for each sheet
		}{
			{"in", func(e fixEditor) error {
				if err := e.(rowEditor).InsertRows("Filtered", 5, 2); err != nil {
					return err
				}
				return e.Set("Filtered", 5, 2, input.Parse("10000", false))
			}, "A3=16184 A10=16184 B3=6184"},
			{"out", func(e fixEditor) error { return e.(rowEditor).DeleteRows("Filtered", 8, 8) }, "A3=6184 A10=6184"},
			{"header", func(e fixEditor) error { return e.(rowEditor).DeleteRows("Filtered", 1, 1) }, "A3=7255 A10=6255 A4=11"},
		} {
			t.Run(c.name, func(t *testing.T) {
				out := editedBy(t, data, c.edit)
				got := sums(t, out)
				for _, w := range strings.Fields(c.want) {
					if cell, v, _ := strings.Cut(w, "="); got[cell] != v {
						t.Errorf("%s = %s, want %s", cell, got[cell], v)
					}
				}
				if res := checkData(t, "a.xlsx", out); len(res.Differ) > 0 {
					t.Errorf("not as the file it wrote reads: %+v", res.Differ)
				}
			})
		}
	})
}

// fmt leaves a filter in use alone: without it, the rows it hides would be
// hidden by hand, and SUBTOTAL(9) would count them.
func TestFormatKeepsChosenFilter(t *testing.T) {
	path := t.TempDir() + "/a.xlsx"
	must(t, os.WriteFile(path, filteredBook(t), 0o644))
	_, err := Format(path, FormatOptions{Preset: style.Default})
	must(t, err)
	out, err := os.ReadFile(path)
	must(t, err)
	wb, err := ReadBytes(out)
	must(t, err)
	for _, s := range wb.Sheets[:3] {
		if want := s.Name != "Buttons"; s.Filtered() != want {
			t.Errorf("%s: a filter in use: %v, want %v", s.Name, s.Filtered(), want)
		}
	}
	if res := checkData(t, "a.xlsx", out); len(res.Differ) > 0 {
		t.Errorf("results no longer hold: %+v", res.Differ)
	}
}

// Taking the filter off shows its rows, as in Excel; one hidden by hand elsewhere stays.
func TestFilterTakenOff(t *testing.T) {
	out := editedBy(t, filteredBook(t), func(e fixEditor) error { return e.(rowEditor).View("Filtered", ViewOptions{NoFilter: true}) })
	if got := sums(t, out); got["A3"] != "7255" || got["A5"] != "6255" {
		t.Errorf("SUBTOTAL(9) = %s, SUBTOTAL(109) = %s; want 7255, 6255", got["A3"], got["A5"])
	}
}
