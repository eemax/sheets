package cli

import (
	"path/filepath"
	"strings"
	"testing"
)

// A sheet copied and renamed in one go: its sparklines and linked shapes read
// the sheet they are on, whatever it was called on the way.
func TestFollowCopyThenRename(t *testing.T) {
	const drawn = "xl/(worksheets/sheet|drawings/drawing)[0-9]+.xml"
	for _, ed := range []string{"always", "never"} {
		for _, c := range []struct {
			about, stdin string
			args         []string
			want         []string
			not          string
		}{
			{"script", "", []string{"script", "BOOK", "-e", `const s = workbook.getWorksheet("T").copy(); s.setName("March")`},
				[]string{"<xm:f>March!B2:C2<", `textlink="March!$B$6"`, "<xm:f>T!B2:C2<", `textlink="T!$B$6"`}, "T (2)"},
			// The names swapped: what is not on either reads the original still.
			{"swap", "sheet copy T B\nsheet rename T Old\nsheet rename B T\n", []string{"do", "BOOK"},
				[]string{"<xm:f>Old!B2:C2<", `textlink="Old!$B$6"`, "<xm:f>T!B2:C2<", `textlink="T!$B$6"`}, "B!"},
		} {
			t.Run(ed+"/"+c.about, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				t.Setenv("SHEETS_UNDO", "off")
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(mustRead(t, "testdata/excel-edits/books/linked.xlsx")))
				args := append([]string{}, c.args...)
				args[1] = p
				if out, code := runCLI(c.stdin, args...); code != 0 {
					t.Fatalf("exit %d: %s", code, out)
				}
				got := followPart(t, p, drawn)
				for _, w := range c.want {
					if !strings.Contains(got, w) {
						t.Errorf("no %s", w)
					}
				}
				if strings.Contains(got, "<xm:f>"+c.not) || strings.Contains(got, `textlink="`+c.not) || strings.Contains(got, "'"+c.not) {
					t.Errorf("something still reads %s", c.not)
				}
			})
		}
	}
}
