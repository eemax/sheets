package xlsx

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// A file without a styles part (the format allows it) takes typed dates and
// percentages, a row with them typed below its table, and fmt.
func TestNoStylesPart(t *testing.T) {
	data := linkedTableParts(t, "")
	bothEditors(t, func(t *testing.T) {
		path := filepath.Join(t.TempDir(), "n.xlsx")
		must(t, os.WriteFile(path, data, 0o644))
		var e linkEditor
		var err error
		if os.Getenv("SHEETS_STREAM") == "never" {
			e, err = OpenEditorData(path, data)
		} else {
			e, err = OpenAuto(path, data)
		}
		must(t, err)
		defer e.Close()
		for ref, v := range map[string]string{"C5": "7", "D5": "2026-01-05", "F5": "12.5%"} {
			r, c, _ := grid.ParseCell(ref)
			must(t, e.Set("Rates", r, c, input.Parse(v, false)))
		}
		must(t, e.Save(false))
		out, err := os.ReadFile(path)
		must(t, err)
		wb, err := ReadBytes(out)
		must(t, err)
		s := wb.Sheet("Rates")
		if d, p := wb.Formats[s.Get(5, 4).Fmt], wb.Formats[s.Get(5, 6).Fmt]; d.Kind != grid.Date || p.Kind != grid.Percent {
			t.Errorf("D5 is shown as %+v and F5 as %+v, want a date and a percentage", d, p)
		}
		if f := wb.Formats[s.Get(2, 3).Fmt]; f.Kind != grid.General {
			t.Errorf("C2, not written, is shown as %+v", f)
		}
		f, err := excelize.OpenReader(bytes.NewReader(out)) // as another program reads it
		must(t, err)
		defer f.Close()
		if v, _ := f.GetCellValue("Rates", "F5"); v != "12.50%" && v != "12.5%" {
			t.Errorf("F5 shows %q", v)
		}
		if n := bytes.Count(out, []byte(stylesPart)); n != 2 { // its entry and the directory's
			t.Errorf("the file names %s %d times", stylesPart, n)
		}
	})
	if again := withStyles(withStyles(data)); !bytes.Equal(again, withStyles(data)) {
		t.Error("a file with a styles part is changed")
	}
	if _, _, err := formatBytes("", data, FormatOptions{}); err != nil {
		t.Errorf("fmt: %v", err)
	}
}
