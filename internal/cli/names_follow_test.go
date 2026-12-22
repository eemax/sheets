package cli

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A name made of a table's column goes on being that column as it grows.
func TestFollowNameOfTableColumnGrows(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		return f.AddTable("Data", &excelize.Table{Range: "A1:D10", Name: "Tb"})
	})
	for _, ed := range []string{"always", "never"} {
		t.Run(ed, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", ed)
			t.Setenv("SHEETS_UNDO", "off")
			p := filepath.Join(t.TempDir(), "book.xlsx")
			writeText(t, p, string(mustRead(t, b)))
			var said string
			for _, c := range [][]string{
				{"name", p, "Tb[W]", "Ws"},
				{"set", p, "Data!F1", "=SUM(Ws)", "Data!G1", "=SUM(Tb[W])"},
				{"write", p, "Data", "--append"},
			} {
				out, code := runCLI("K\tW\nnew\t1000\n", c...)
				if code != 0 {
					t.Fatal(out)
				}
				said = out
			}
			got, _ := runCLI("", "read", p, "Data!F1:G1", "--format", "tsv")
			if v := strings.Fields(got); len(v) < 2 || v[len(v)-1] != v[len(v)-2] {
				t.Errorf("SUM(Ws) and SUM(Tb[W]) differ: %q\nsaid: %s", got, said)
			}
		})
	}
}

// Renaming a name to a LET parameter's is refused in a name, as in a cell.
func TestFollowRenameIntoParameter(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if err := f.SetDefinedName(&excelize.DefinedName{Name: "Rate", RefersTo: "Data!$B$3"}); err != nil {
			return err
		}
		if err := f.SetDefinedName(&excelize.DefinedName{Name: "Calc", RefersTo: "_xlfn.LET(_xlpm.x,2,_xlpm.x*Rate)"}); err != nil {
			return err
		}
		return f.SetCellFormula("Data", "F1", "Calc")
	})
	t.Setenv("SHEETS_UNDO", "off")
	out, code := runCLI("", "name", b, "--rename", "Rate", "x")
	if code == 0 {
		list, _ := runCLI("", "name", b, "--list")
		t.Errorf("not refused: %s\nnow: %s", out, list)
	}
}

func TestFollowChartSheetMove(t *testing.T) {
	b := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("Last"); err != nil {
			return err
		}
		return f.AddChartSheet("Graph", &excelize.Chart{Type: excelize.Line, Series: []excelize.ChartSeries{{Values: "Data!$C$2:$C$10"}}})
	})
	t.Setenv("SHEETS_UNDO", "off")
	defer func() {
		if r := recover(); r != nil {
			t.Errorf("panic: %v", r)
		}
	}()
	if out, code := runCLI("", "sheet", "move", b, "Last", "--first"); code != 0 {
		t.Error(out)
	}
}
