package cli

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const excelEdits = "testdata/excel-edits"

// TestExcelEdits holds sheets' edits to what desktop Excel did with the same
// ones (docs/excel-oracle.md): each scenario of testdata/excel-edits/cases
// is run by both editors and what the file then holds is compared with
// Excel's, line for line. An edit sheets gets wrong today is in known.txt
// with its finding; a fix removes the line.
func TestExcelEdits(t *testing.T) {
	edits, err := excel.ReadEdits(filepath.Join(excelEdits, "cases"), "../..")
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) < 14 {
		t.Fatalf("%d scenarios, want the 14 bugs' at least", len(edits))
	}
	known := map[string]string{} // "<name> <editor>": the finding
	b, err := os.ReadFile(filepath.Join(excelEdits, "known.txt"))
	if err != nil {
		t.Fatal(err)
	}
	for _, l := range strings.Split(string(b), "\n") {
		if f := strings.Fields(l); len(f) == 3 && f[0] != "#" {
			known[f[1]+" "+f[2]] = f[0]
		}
	}
	t.Setenv("SHEETS_CACHE_DIR", t.TempDir())
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	for _, e := range edits {
		file := filepath.Join(excelEdits, e.Name+".txt")
		b, err := os.ReadFile(file)
		if err != nil {
			t.Fatalf("%s has no recorded answer: scripts/oracle.sh record-edits %s", e.Name, e.Name)
		}
		want, err := excel.ParseEditAnswer(file, b)
		if err != nil {
			t.Fatal(err)
		}
		if want.Asked != e.Sum() {
			t.Fatalf("%s: the scenario changed since Excel was asked: scripts/oracle.sh record-edits %s", e.Name, e.Name)
		}
		for _, editor := range []string{"always", "never"} {
			key := e.Name + " " + editor
			t.Run(strings.ReplaceAll(key, " ", "/"), func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", editor)
				var diff string
				for i := 0; i < e.Repeat && diff == ""; i++ {
					diff = runEdit(t, e, want.After)
				}
				switch id := known[key]; {
				case diff == "" && id != "":
					t.Errorf("sheets does now what Excel does: remove %q from known.txt", id+" "+key)
				case diff != "" && id == "":
					t.Errorf("not what Excel does:\n%s", diff)
				case diff != "":
					t.Logf("known, %s:\n%s", id, diff)
				}
				delete(known, key)
			})
		}
	}
	for k, id := range known {
		t.Errorf("known.txt names no edit: %s %s", id, k)
	}
}

// runEdit gives what sheets' file holds that Excel's does not (+), and the
// other way (-), or "".
func runEdit(t *testing.T, e *excel.Edit, want []string) string {
	book := filepath.Join(t.TempDir(), "book.xlsx")
	if err := os.WriteFile(book, e.Before, 0o644); err != nil {
		t.Fatal(err)
	}
	var said strings.Builder
	for _, c := range e.Commands {
		args := slices.Clone(c)
		for i := range args {
			if args[i] == "BOOK" {
				args[i] = book
			}
		}
		in := ""
		if i := slices.Index(args, "<"); i > 0 {
			args, in = args[:i], args[i+1]
		}
		var out bytes.Buffer
		if code := Main(args, strings.NewReader(in), &out, &out); code != 0 {
			fmt.Fprintf(&said, "! %s: %s\n", c[0], out.String())
		}
	}
	b, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	if bad := excel.Broken(b); bad != "" {
		return said.String() + "! a part Excel cannot read: " + bad
	}
	saved, err := excel.ReadBook(b)
	if err != nil {
		return said.String() + "! " + err.Error()
	}
	got := saved.Dump()
	for _, l := range want {
		if !slices.Contains(got, l) {
			said.WriteString("- " + l + "\n")
		}
	}
	for _, l := range got {
		if !slices.Contains(want, l) {
			said.WriteString("+ " + l + "\n")
		}
	}
	if said.Len() == 0 && !slices.Equal(got, want) {
		return "the same lines in another order"
	}
	return said.String()
}
