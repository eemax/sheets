package cli

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"sort"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/xlsx"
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
	// Preserve the detector's existing set of scenarios. Sample from that
	// set only, so each selected representative really runs, in both editors.
	if raceSlow > 1 {
		edits = slices.DeleteFunc(edits, func(e *excel.Edit) bool {
			return (strings.HasPrefix(e.Name, "filter-") || strings.HasPrefix(e.Name, "series-")) && !slices.Contains([]string{"filter-edit-clear-one", "series-table", "series-steps"}, e.Name)
		})
	}
	commands := make([][]string, len(edits))
	for i, e := range edits {
		for _, args := range e.Commands {
			commands[i] = append(commands[i], testwork.Command(args))
		}
	}
	keep := testwork.Cover(commands)
	for i, e := range edits {
		if !keep[i] && os.Getenv("ORACLE_KNOWN") == "" {
			continue
		}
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
		if len(e.Commands) == 0 {
			continue // no command makes it: TestTableRowsAsExcel holds the editor to it
		}
		// The same question and recorded answer for both editors and all repeats.
		before, err := excel.ReadBook(e.Before)
		if err != nil {
			t.Fatal(err)
		}
		was, after := e.Shows(before), slices.Clone(want.After)
		plainFormats(was)
		plainFormats(after)
		changed := !slices.Equal(was, after) && len(want.Refused) == 0
		for _, editor := range []string{"always", "never"} {
			key := e.Name + " " + editor
			t.Run(strings.ReplaceAll(key, " ", "/"), func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", editor)
				var diff string
				for i := 0; i < e.Repeat && diff == ""; i++ {
					diff = runEdit(t, e, after, changed)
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
func runEdit(t *testing.T, e *excel.Edit, want []string, changed bool) string {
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
	if changed {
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
	plainFormats(got)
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
	wantAt, wanted := ofSheets(want)
	gotAt, had := ofSheets(got)
	for i, l := range want {
		if !had[wantAt[i]+l] {
			said.WriteString("- " + l + "\n")
		}
	}
	for i, l := range got {
		if !wanted[gotAt[i]+l] {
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

// ofSheets gives what comes before each line to tell its sheet, whose cells stand
// under "sheet <name>": B3 of one sheet is not B3 of another. The rest of the lines
// name theirs.
func ofSheets(lines []string) (at []string, have map[string]bool) {
	at, have = make([]string, len(lines)), map[string]bool{}
	sheet := ""
	for i, l := range lines {
		if name, ok := strings.CutPrefix(l, "sheet "); ok {
			sheet = name + "\n"
		}
		if strings.Contains(l, "\t") {
			at[i] = sheet
		}
		have[at[i]+l] = true
	}
	return at, have
}

// plainFormats writes number formats without the backslashes Excel puts before what
// needs none (yyyy\-mm\-dd): the same format, however the file spells it.
func plainFormats(lines []string) {
	for i, l := range lines {
		if strings.Contains(l, " filter name is ") {
			lines[i] = strings.ReplaceAll(l, "'", "") // quotes a name does without
		}
		if strings.Contains(l, " autoFilter ref=") { // as a file has them that spells out what holds anyway
			lines[i] = strings.NewReplacer(` hiddenButton="0"`, "", ` showButton="1"`, "").Replace(l)
		}
		if strings.Contains(l, " shows as ") {
			lines[i] = strings.NewReplacer(`\-`, "-", `\ `, " ").Replace(l)
		}
	}
}

// Rows put into the middle of a table's own columns, which no command does: the
// editor is held to what Excel does with folded and hidden rows, and with rules
// over the table and the cells beside it.
var checkOver = regexp.MustCompile(`^(on \w+: validation over )(.*)( says .*)$`)

func TestTableRowsAsExcel(t *testing.T) {
	t.Setenv("SHEETS_CACHE", "off")
	t.Setenv("SHEETS_UNDO", "off")
	all := grid.Range{R1: 1, C1: 1, R2: 7, C2: 3}
	held := 0
	edits, err := excel.ReadEdits(filepath.Join(excelEdits, "cases"), "../..")
	if err != nil {
		t.Fatal(err)
	}
	insert := regexp.MustCompile(`^insert into range \(range "A(\d+):C\d+" of worksheet "(\w+)" of wb\)`)
	for _, e := range edits {
		if len(e.Commands) > 0 || strings.HasPrefix(e.Name, "filter-") || strings.HasPrefix(e.Name, "series-") {
			continue // those record what sheets does otherwise, or has no command for
		}
		held++
		t.Run(e.Name, func(t *testing.T) {
			b, err := os.ReadFile(filepath.Join(excelEdits, e.Name+".txt"))
			if err != nil {
				t.Fatal(err)
			}
			want, err := excel.ParseEditAnswer(e.Name, b)
			if err != nil {
				t.Fatal(err)
			}
			book := filepath.Join(t.TempDir(), "book.xlsx")
			if err := os.WriteFile(book, e.Before, 0o644); err != nil {
				t.Fatal(err)
			}
			run := func(args ...string) {
				var out bytes.Buffer
				if code := Main(args, strings.NewReader(""), &out, &out); code > 1 {
					t.Fatalf("%v: %s", args, out.String())
				}
			}
			if strings.Contains(e.Name, "-hidden-") {
				run("view", book, "Fixed", "--hide", "5:5")
			}
			ed, err := xlsx.OpenEditor(book, false)
			if err != nil {
				t.Fatal(err)
			}
			at := 0
			for _, l := range e.Script {
				g := insert.FindStringSubmatch(l)
				if g == nil {
					if !strings.Contains(e.Name, "-hidden-") && !strings.HasPrefix(l, "set ") {
						t.Fatalf("no row put in: %v", l)
					}
					continue
				}
				at, _ = strconv.Atoi(g[1])
				if err = ed.InsertTableRows(g[2], all, at, 1); err != nil {
					break
				}
			}
			if at == 0 {
				t.Fatalf("no row put in: %v", e.Script)
			}
			if len(want.Refused) > 0 {
				// Under a filter Excel refuses it anywhere; the editor where a
				// hidden row would come to hide other cells.
				if at < 6 && err == nil {
					t.Fatal("Excel refuses it")
				}
				return
			}
			if err != nil {
				t.Fatal(err)
			}
			if err := ed.Save(false); err != nil {
				t.Fatal(err)
			}
			run("check", book, "--fix")
			if b, err = os.ReadFile(book); err != nil {
				t.Fatal(err)
			}
			saved, err := excel.ReadBook(b)
			if err != nil {
				t.Fatal(err)
			}
			got := e.Shows(saved)
			if e.Name == "rules-parted-insert" {
				// A rule that reads the row below its own: Excel moves what row 2
				// reads too, though that did not move (docs/excel-findings.md,
				// rule-reads-below). Here each cell reads what it read.
				lost := func(l string) bool { return strings.HasPrefix(l, "on Lost: rule") }
				for _, l := range []string{"on Lost: rule 2, expression over A2:E2 A4:C11 says IFERROR($B3,99)>4", "on Lost: rule 5, expression over A3:E3 D4:E10 says IFERROR($B5,99)>4"} {
					if !slices.Contains(got, l) {
						t.Errorf("no %q in\n%s", l, strings.Join(got, "\n"))
					}
				}
				got, want.After = slices.DeleteFunc(got, lost), slices.DeleteFunc(want.After, lost)
			}
			for _, ls := range [][]string{got, want.After} {
				for i, l := range ls { // a validation says the same whichever of its ranges comes first
					if g := checkOver.FindStringSubmatch(l); g != nil {
						rs := strings.Fields(g[2])
						slices.Sort(rs)
						ls[i] = g[1] + strings.Join(rs, " ") + g[3]
					}
				}
			}
			for i := range max(len(got), len(want.After)) {
				if i >= len(got) || i >= len(want.After) || got[i] != want.After[i] {
					t.Fatalf("not what Excel does:\ngot  %s\nwant %s", strings.Join(got[min(i, len(got)):], "\n     "), strings.Join(want.After[min(i, len(want.After)):], "\n     "))
				}
			}
		})
	}
	if held < 12 {
		t.Errorf("%d edits held, want 12", held)
	}
}
