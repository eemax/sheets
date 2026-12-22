package cli

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

const excelEdits = "testdata/excel-edits"

// TestExcelEdits holds sheets' edits to what desktop Excel did with the same
// ones (docs/excel-oracle.md): each scenario of testdata/excel-edits/cases
// is run by both editors and what the file then holds is compared with
// Excel's, line for line. An edit sheets gets wrong today is in known.txt
// with its finding and what sheets does instead: doing something else wrong
// fails too, and a fix removes the line.
//
// ORACLE_KNOWN=<file> writes known.txt as it should be now there; a new
// difference's finding is "?".
func TestExcelEdits(t *testing.T) {
	edits, err := excel.ReadEdits(filepath.Join(excelEdits, "cases"), "../..")
	if err != nil {
		t.Fatal(err)
	}
	if len(edits) < 14 {
		t.Fatalf("%d scenarios, want the 14 bugs' at least", len(edits))
	}
	type today struct{ finding, does string }
	known := map[string]today{} // by "<name> <editor>"
	b, err := os.ReadFile(filepath.Join(excelEdits, "known.txt"))
	if err != nil {
		t.Fatal(err)
	}
	var head, now []string
	for i, l := range strings.Split(strings.TrimSpace(string(b)), "\n") {
		if strings.HasPrefix(l, "#") {
			head = append(head, l)
			continue
		}
		key, does, _ := strings.Cut(l, "\t")
		f := strings.Fields(key)
		does, err := strconv.Unquote(does)
		if len(f) != 3 || err != nil {
			t.Fatalf("known.txt:%d: want a finding, a scenario, an editor, a tab and what sheets does, quoted: %s", i+1, l)
		}
		key = f[1] + " " + f[2]
		if _, twice := known[key]; twice {
			t.Fatalf("known.txt:%d: %s twice", i+1, key)
		}
		known[key] = today{f[0], does}
		// Checked here, as go test -run may run a few of the edits only.
		if !slices.ContainsFunc(edits, func(e *excel.Edit) bool { return e.Name == f[1] }) || f[2] != "always" && f[2] != "never" {
			t.Errorf("known.txt:%d names no edit: %s", i+1, l)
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
					diff = runEdit(t, e, want)
				}
				does := diff
				if e.Repeat > 1 && diff != "" { // it varies from run to run: what kind of wrong is all that holds
					does = "wrong cells"
					if strings.Contains(diff, unopened) {
						does = "a file Excel does not open"
					}
				}
				k, listed := known[key]
				switch {
				case diff == "" && listed:
					t.Errorf("sheets does now what Excel does: remove %q from known.txt", k.finding+" "+key)
				case diff != "" && !listed:
					t.Errorf("not what Excel does:\n%s", diff)
				case does != k.does:
					t.Errorf("%s: still not what Excel does, but no longer what known.txt says either.\nnow:\n%s\nknown.txt:\n%s", k.finding, does, k.does)
				case diff != "":
					t.Logf("known, %s:\n%s", k.finding, diff)
				}
				if diff != "" {
					if !listed {
						k.finding = "?"
					}
					now = append(now, fmt.Sprintf("%s %s\t%s", k.finding, key, strconv.Quote(does)))
				}
			})
		}
	}
	if out := os.Getenv("ORACLE_KNOWN"); out != "" {
		sort.Strings(now)
		if err := os.WriteFile(out, []byte(strings.Join(append(head, now...), "\n")+"\n"), 0o644); err != nil {
			t.Fatal(err)
		}
	}
}

// unopened starts what runEdit says of a file Excel calls damaged.
const unopened = "! Excel does not open the file: "

// runEdit gives what sheets' file holds that Excel's does not (+), the other
// way (-), and what sheets refused (!), or "". Refusing an edit is right
// where Excel, too, refused it or leaves the workbook as it was.
func runEdit(t *testing.T, e *excel.Edit, answer *excel.EditAnswer) string {
	want := answer.After
	book := filepath.Join(t.TempDir(), "book.xlsx")
	if err := os.WriteFile(book, e.Before, 0o644); err != nil {
		t.Fatal(err)
	}
	var said, no strings.Builder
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
			fmt.Fprintf(&no, "! %s: %s\n", c[0], strings.ReplaceAll(strings.TrimSpace(out.String()), book, "BOOK"))
		}
	}
	before, err := excel.ReadBook(e.Before)
	if err != nil {
		t.Fatal(err)
	}
	if !slices.Equal(e.Shows(before), want) && len(answer.Refused) == 0 {
		said.WriteString(no.String())
	}
	b, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	if bad := excel.Broken(b); bad != "" {
		return said.String() + unopened + bad
	}
	saved, err := excel.ReadBook(b)
	if err != nil {
		return said.String() + unopened + err.Error()
	}
	got := e.Shows(saved)
	if no.Len() > 0 && bytes.Equal(b, e.Before) {
		// Refused, and not written: results the book never stored are not
		// a difference.
		for i, l := range got {
			for _, w := range want {
				if g, x := strings.SplitN(l, "\t", 3), strings.SplitN(w, "\t", 3); len(g) == 3 && len(x) == 3 && g[1] == "blank" && g[0] == x[0] && g[2] == x[2] {
					got[i] = w
				}
			}
		}
		if slices.Equal(got, want) {
			return ""
		}
	}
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
	// Excel lists a sheet's tables in an order of its own.
	cells := func(ls []string) (out []string) {
		for _, l := range ls {
			if !strings.HasPrefix(l, "table ") && !strings.HasPrefix(l, "in ") {
				out = append(out, l)
			}
		}
		return out
	}
	if said.Len() == 0 && !slices.Equal(cells(got), cells(want)) {
		return "the same lines in another order"
	}
	return said.String()
}
