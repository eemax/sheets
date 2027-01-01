package xlsx

import (
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

func TestImportPastLastRow(t *testing.T) {
	s := grid.NewSheet("Tall")
	s.SetRow(grid.MaxRows+1, []grid.Cell{{Kind: grid.Text, Text: "end"}})
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s}}
	if _, err := ValuePackage(wb); err == nil || !strings.Contains(err.Error(), "1048577") || !strings.Contains(err.Error(), "split") {
		t.Fatal(err)
	}
}

func TestStyleCapacity(t *testing.T) {
	for _, n := range []int{excelize.MaxCellStyles, maxCellStyles} {
		f := excelize.NewFile()
		defer f.Close()
		if _, err := f.GetStyle(0); err != nil {
			t.Fatal(err)
		}
		// Build the full table in one go; do not search it n times.
		x := f.Styles.CellXfs
		x.Xf, x.Count = slices.Repeat(x.Xf[:1], n), n
		if _, err := newCellStyle(f, &excelize.Style{Font: &excelize.Font{Bold: true}}); err == nil || !strings.Contains(err.Error(), strconv.Itoa(n+1)) || !strings.Contains(err.Error(), "reuse") {
			t.Fatalf("%d: %v", n, err)
		}
	}
}

func TestImportedNotesAndLinks(t *testing.T) {
	s := grid.NewSheet("S")
	b := &bringing{sheet: s, own: s.Name}
	s.Notes = []grid.Note{{Row: 2, Col: 2, Author: strings.Repeat("a", 256)}}
	if err := b.checkNotesAndLinks(); err == nil || !strings.Contains(err.Error(), "S!B2") {
		t.Fatal(err)
	}
	s.Notes = nil
	s.Links = []grid.Link{{Row: 1, Col: 3, URL: strings.Repeat("x", 2080)}}
	if err := b.checkNotesAndLinks(); err == nil || !strings.Contains(err.Error(), "S!C1") {
		t.Fatal(err)
	}
	if err := CheckLinkCount("S", maxLinks); err != nil {
		t.Fatal(err)
	}
	if err := CheckLinkCount("S", maxLinks+1); err == nil || !strings.Contains(err.Error(), "65531") {
		t.Fatal(err)
	}
}
