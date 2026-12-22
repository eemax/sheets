package xlsx

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

const linksBook = "../cli/testdata/excel-edits/books/linked.xlsx"

// A sheet renamed and then copied in one go: the copy's sparklines and shapes
// read the copy, and what is drawn from a part of its own is said to be left.
func TestCopyRenamedLinks(t *testing.T) {
	data, err := os.ReadFile(linksBook)
	if err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct{ sheet, left string }{{"N", ""}, {"T", "charts and pictures are not copied"}} {
		file := filepath.Join(t.TempDir(), "book.xlsx")
		if err := os.WriteFile(file, data, 0o644); err != nil {
			t.Fatal(err)
		}
		e, err := OpenEditor(file, false)
		if err != nil {
			t.Fatal(err)
		}
		if err := e.RenameSheet(c.sheet, "New name"); err != nil {
			t.Fatal(err)
		}
		notes, err := e.CopySheet("New name", "Copy")
		if err != nil {
			t.Fatal(err)
		}
		if got := strings.Contains(strings.Join(notes, "\n"), "not copied"); got != (c.left != "") {
			t.Errorf("%s: notes %q, want %q", c.sheet, notes, c.left)
		}
		b, err := serialize(e.f, e.patches)
		if err != nil {
			t.Fatal(err)
		}
		p, parts, err := openPkg(b)
		if err != nil {
			t.Fatal(err)
		}
		x, err := p.read(parts["Copy"])
		if err != nil {
			t.Fatal(err)
		}
		n := 0
		for _, el := range sparklineEl.FindAll(x, -1) {
			if n++; !strings.Contains(string(el), "<xm:f>Copy!") {
				t.Errorf("%s: a sparkline of the copy is %s", c.sheet, el)
			}
		}
		if n == 0 {
			t.Errorf("%s: the copy has no sparklines", c.sheet)
		}
		sp := p.sheetParts(parts["Copy"])
		d, err := p.read(sp.drawing)
		if err != nil {
			t.Fatalf("%s: the copy has no drawing: %v", c.sheet, err)
		}
		if s := string(d); !strings.Contains(s, `textlink="Copy!`) || strings.Contains(s, `textlink="`+c.sheet+"!") || strings.Contains(s, "graphicFrame") {
			t.Errorf("%s: the copy's drawing is %s", c.sheet, s)
		}
	}
}

// A rule over several cells keeps what is not fixed, which is another cell for
// each of them.
func TestRegrowRules(t *testing.T) {
	refs := func(f, home string) string { return formula.MoveTotal(f, home, "U", 1, 4, 6, 9) }
	for in, want := range map[string]string{
		"B6>$B$6":           "B6>$B$9",
		"$B6=SUM($B$2:B6)":  "$B6=SUM($B$2:B6)",
		"U!B$6+Other!$B$6":  "U!B$9+Other!$B$6",
		`"$B$6"&$B$6`:       `"$B$6"&$B$9`,
		"SUM($B$2:$B$6)>$7": "SUM($B$2:$B$9)>$7",
	} {
		if got := formula.FixedRefs(in, "U", refs); got != want {
			t.Errorf("%s gives %s, want %s", in, got, want)
		}
	}
}
