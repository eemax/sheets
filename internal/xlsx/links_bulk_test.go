package xlsx

import (
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// A relationship added after the first must be fresh too. Check the
// addresses after a copy across sheets, a sort, then an overlapping move.
func TestCarryLinkTargets(t *testing.T) {
	data := made(t, false, func(f *excelize.File) {
		for i := 1; i <= 5; i++ {
			ref := grid.CellName(i, 1)
			must(t, f.SetCellInt("Src", ref, int64(i)))
			must(t, f.SetCellHyperLink("Src", ref, fmt.Sprintf("https://example.org/%d", i), "External"))
		}
		must(t, f.SetCellHyperLink("Rates", "B4", "https://example.org/old", "External"))
		must(t, f.SetCellHyperLink("Rates", "D4", "https://example.org/keep", "External"))
	})
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		must(t, os.WriteFile(file, data, 0600))
		e := open(file).(payloadEditor)
		defer e.Close()
		_, err := e.CopyRange("Src", rng("A1:A5"), "Rates", rng("B2"), CopyOptions{})
		must(t, err)
		_, err = e.SortRange("Rates", rng("B2:B6"), []SortKey{{Col: 2, Desc: true}})
		must(t, err)
		_, err = e.MoveRange("Rates", rng("B2:B6"), "Rates", rng("B3"))
		must(t, err)
		must(t, e.Save(false))
		validPackage(t, file)
		wb := read(t, file)
		for _, sheet := range []string{"Src", "Rates"} {
			links := wb.Sheet(sheet).Links
			want := 5
			if sheet == "Rates" {
				want++
			}
			if len(links) != want {
				t.Fatalf("%s: %+v", sheet, links)
			}
			for i := range links {
				row, col, url := i+1, 1, fmt.Sprintf("https://example.org/%d", i+1)
				if sheet == "Rates" {
					row, col = 7-i, 2
					if i == 5 {
						row, col, url = 4, 4, "https://example.org/keep"
					}
				}
				if !slices.Contains(links, grid.Link{Row: row, Col: col, URL: url}) {
					t.Errorf("%s: missing %s at %d,%d in %+v", sheet, url, row, col, links)
				}
			}
		}
	})
}
