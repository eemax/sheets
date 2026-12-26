package xlsx

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A result that sheets stored itself, and gets otherwise now, is not said to be Excel's:
// it is out of date, and what reads it too. In a file Excel made, nobody can tell.
func TestCheckOwnResults(t *testing.T) {
	name := filepath.Join(t.TempDir(), "own.xlsx")
	ed, err := OpenEditor(name, true)
	if err != nil {
		t.Fatal(err)
	}
	if _, _, err := ed.EnsureSheet("S"); err != nil {
		t.Fatal(err)
	}
	for row, v := range []input.Value{{Kind: grid.Number, Num: 40}, {Formula: "A1+2"}, {Formula: "A2*2"}, {Formula: "A1/4"}} {
		if err := ed.Set("S", row+1, 1, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := ed.Save(false); err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(name)
	if err != nil {
		t.Fatal(err)
	}
	// As an earlier sheets would have left it, that got A2 wrong, and with it A3.
	for _, app := range []string{"sheets", "Microsoft Excel"} {
		o, err := openPackage(data)
		if err != nil {
			t.Fatal(err)
		}
		_, _, sheets, err := o.p.workbookParts()
		if err != nil {
			t.Fatal(err)
		}
		parts := map[string][]byte{}
		for _, part := range sheets {
			b, _ := o.p.raw(part)
			parts[strings.ToLower(part)] = bytes.Replace(bytes.Replace(b, []byte("<v>42</v>"), []byte("<v>41</v>"), 1), []byte("<v>84</v>"), []byte("<v>82</v>"), 1)
		}
		b, _ := o.p.raw("docProps/app.xml")
		parts["docprops/app.xml"] = bytes.Replace(b, []byte(">sheets<"), []byte(">"+app+"<"), 1)
		if err := o.p.restamp(parts, ""); err != nil {
			t.Fatal(err)
		}
		old, err := o.p.repack(data, parts)
		if err != nil {
			t.Fatal(err)
		}
		res, err := CheckResults(name, old, CheckOptions{})
		if err != nil {
			t.Fatal(err)
		}
		if !res.Saved {
			t.Errorf("%s: not known to be saved by sheets", app)
		}
		if app == "Microsoft Excel" {
			if len(res.Differ) != 1 || len(res.Changes) != 0 {
				t.Errorf("%s: %d differ, %d changes", app, len(res.Differ), len(res.Changes))
			}
			continue
		}
		if len(res.Differ) != 0 || len(res.Changes) != 2 || !res.Changes[0].Own || res.Vouched != 1 || res.Stale != 2 {
			t.Fatalf("%s: %+v", app, res)
		}
		wb, err := ReadBytes(res.Data)
		if err != nil {
			t.Fatal(err)
		}
		for row, want := range []float64{40, 42, 84, 10} {
			if c := wb.Sheets[0].Get(row+1, 1); c.Num != want || c.Pending {
				t.Errorf("A%d: %v (pending %v), not %v", row+1, c.Num, c.Pending, want)
			}
		}
		again, err := CheckResults(name, res.Data, CheckOptions{})
		if err != nil || len(again.Changes)+len(again.Differ) != 0 {
			t.Errorf("fixed, and not at rest: %v %+v", err, again)
		}
	}
}
