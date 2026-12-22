package cli

import (
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// A ledger's running balance (=N(C{r-1})+B{r}) as a calculated column.
// After a row is inserted or deleted at its top, rows added at its end must
// go on from the row above them.
func TestFollowRunningBalance(t *testing.T) {
	src := followBook(t, func(f *excelize.File) error {
		if _, err := f.NewSheet("L"); err != nil {
			return err
		}
		for r, row := range [][]any{{"Ledger"}, {"2026"}, {"Day", "In", "Bal"}, {"a", 1}, {"b", 2}, {"c", 3}, {"d", 4}} {
			cell, _ := excelize.CoordinatesToCellName(1, r+1)
			if err := f.SetSheetRow("L", cell, &row); err != nil {
				return err
			}
			if r > 2 {
				c, _ := excelize.CoordinatesToCellName(3, r+1)
				up, _ := excelize.CoordinatesToCellName(3, r)
				in, _ := excelize.CoordinatesToCellName(2, r+1)
				if err := f.SetCellFormula("L", c, "N("+up+")+"+in); err != nil {
					return err
				}
			}
		}
		return f.AddTable("L", &excelize.Table{Range: "A3:C7", Name: "Led"})
	})
	b := filepath.Join(t.TempDir(), "ledger.xlsx")
	rewriteParts(t, src, b, func(name string, b []byte) []byte {
		if !strings.HasPrefix(name, "xl/tables/") {
			return b
		}
		s := strings.Replace(string(b), `name="Bal"></tableColumn>`, `name="Bal"><calculatedColumnFormula>N(C3)+B4</calculatedColumnFormula></tableColumn>`, 1)
		if !strings.Contains(s, "calculatedColumnFormula") {
			t.Fatal("fixture: ", s)
		}
		return []byte(s)
	})
	for _, ed := range []string{"always", "never"} {
		for _, c := range []struct {
			edit []string
			last string // the row appended
			want string
		}{
			{[]string{"rows", "insert", "L!4"}, "C9", "=N(C8)+B9"},
			{[]string{"rows", "delete", "L!4"}, "C7", "=N(C6)+B7"},
		} {
			t.Run(ed+"/"+c.edit[1], func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				t.Setenv("SHEETS_UNDO", "off")
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(mustRead(t, b)))
				if out, code := runCLI("", c.edit[0], c.edit[1], p, c.edit[2]); code != 0 {
					t.Fatal(out)
				}
				said, code := runCLI("Day\tIn\ne\t5\n", "write", p, "L", "--append")
				if code != 0 {
					t.Fatal(said)
				}
				out, _ := runCLI("", "read", p, "L!"+c.last, "--formulas")
				if !strings.Contains(out, c.want+"\n") {
					t.Errorf("want %s, got\n%s\nsaid: %s", c.want, out, said)
				}
			})
		}
	}
}
