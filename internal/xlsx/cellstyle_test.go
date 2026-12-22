package xlsx

import (
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A format read, and written again with something changed, keeps its colours,
// however the file writes them.
func TestCellStyleColors(t *testing.T) {
	f, err := excelize.OpenFile("testdata/colored-table.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	for _, themed := range []bool{true, false} {
		if !themed {
			f.Theme = nil
		}
		for cell, want := range map[string]excelize.Style{
			"B2": {Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"FFFF00"}}},
			"B3": {Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"92D050"}}},
			"A4": {Fill: excelize.Fill{Type: "pattern", Pattern: 1, Color: []string{"8CB2D9"}}},
			"A3": {Border: []excelize.Border{{Type: "left", Color: "000000", Style: 1}, {Type: "top", Color: "00FF00", Style: 1}}},
			"B4": {Font: &excelize.Font{Color: "FF0000"}},
		} {
			id, err := f.GetCellStyle("D", cell)
			if err != nil {
				t.Fatal(err)
			}
			for range 2 { // as opened, and as written again
				s, err := CellStyle(f, id)
				if err != nil {
					t.Fatal(err)
				}
				switch {
				case want.Font != nil && s.Font.Color != want.Font.Color,
					want.Border != nil && !reflect.DeepEqual(s.Border, want.Border),
					want.Fill.Type != "" && !reflect.DeepEqual(s.Fill, want.Fill):
					t.Errorf("%s (theme %v): %+v, font %+v", cell, themed, s, s.Font)
				}
				s.Alignment = &excelize.Alignment{Horizontal: "center"}
				normalizeFill(s)
				if id, err = f.NewStyle(s); err != nil {
					t.Fatal(err)
				}
			}
		}
	}
	if _, err := f.WriteToBuffer(); err != nil {
		t.Fatal(err)
	}
	data, _ := f.Pkg.Load("xl/styles.xml")
	for _, m := range regexp.MustCompile(`rgb="([^"]*)"`).FindAllStringSubmatch(string(data.([]byte)), -1) {
		if len(m[1]) != 8 {
			t.Errorf("a colour written as %q", m[1])
		}
	}
}

// Formats are read with CellStyle alone.
func TestCellStyleOnly(t *testing.T) {
	files, err := filepath.Glob("../*/*.go")
	if err != nil || len(files) == 0 {
		t.Fatal(files, err)
	}
	for _, name := range files {
		if strings.HasSuffix(name, "_test.go") || filepath.Base(name) == "cellstyle.go" {
			continue
		}
		src, err := os.ReadFile(name)
		if err != nil {
			t.Fatal(err)
		}
		if strings.Contains(string(src), ".GetStyle(") {
			t.Errorf("%s reads a format with excelize's GetStyle: use CellStyle", name)
		}
	}
}
