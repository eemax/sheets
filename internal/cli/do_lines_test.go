package cli

import (
	"fmt"
	"math/rand/v2"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// A batch some of whose lines need the rows of the file and others go without leaves the
// file, and says, what it does where all have them; and a held workbook has the same bytes.
func TestLinesOfABatch(t *testing.T) {
	start := filepath.Join(t.TempDir(), "start.xlsx")
	var csv strings.Builder
	csv.WriteString("Rep,Units,Price\n")
	for i := range 40 {
		fmt.Fprintf(&csv, "Rep %d,%d,%d.5\n", i%7, i*37%50, i%9)
	}
	if out, code := runCLI(csv.String(), "write", start, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	lines := []string{
		"set Data!D1 Total", "set Data!D2:D41 =B{r}*C{r}", "fmt", "sheet add Notes", "set Notes!A1 hello", "sheet add Other",
		"cond Data!B2:B41 '> 20' color=red", "cond Data!C2:C41 '> 5' bold", "validate Data!B2:B41 whole '>=' 0", "style Data!A2:A9 bold",
		"note Data!A3 look", "sort Data Units:desc", "rows insert Data!5", "rows delete Data!7", "cols insert Data!B", "view Data --zoom 90",
		"read Data!A1:C4", "lint", "copy Data!A2:B4 Data!H2", "sheet rename Notes Words", "chart add Data --type bar --x Rep --y Units",
		"name Data!$B$2 Limit", "query \"select Rep, count(*) as n from Data group by Rep\" --into Sums!A1", "fmt Data", "clear Data!A9:B9", "check",
	}
	pick := rand.New(rand.NewPCG(1, 9))
	went := 0
	WentWhole = func(string) { went++ }
	defer func() { WentWhole, Whole = nil, false }()
	mixed := 0
	for round := range 150 {
		var batch []string
		for range 3 + pick.IntN(6) {
			batch = append(batch, lines[pick.IntN(len(lines))])
		}
		script := strings.Join(batch, "\n") + "\n"
		var files [3][]byte
		var said [2]string
		var codes [2]int
		for i, whole := range []bool{false, true} {
			Whole = whole
			at := filepath.Join(t.TempDir(), "book.xlsx")
			if err := os.WriteFile(at, mustRead(t, start), 0o600); err != nil {
				t.Fatal(err)
			}
			said[i], codes[i] = runCLI(script, "do", at)
			said[i] = strings.ReplaceAll(said[i], filepath.Dir(at), "")
			files[i] = mustRead(t, at)
		}
		Whole = false
		if said[0] != said[1] || codes[0] != codes[1] {
			t.Errorf("round %d, %q says\n%s\nwith the rows\n%s", round, batch, said[0], said[1])
			continue
		}
		if err := xlsxtest.SameSpelledOut(files[0], files[1]); err != nil {
			t.Errorf("round %d, %q: %v", round, batch, err)
		}
		if codes[0] != 0 {
			continue
		}
		var steps []HeldStep
		for _, l := range batch {
			st, err := parseScript(l)
			if err != nil {
				t.Fatal(err)
			}
			steps = append(steps, HeldStep{Args: st[0].args})
		}
		if spliced(steps) {
			mixed++
		}
		run, err := RunHeld("book.xlsx", xlsx.NewState(mustRead(t, start)), steps)
		if err != nil {
			continue // a check that finds something ends a batch of a program no other way
		}
		files[2] = mustData(t, run.After)
		if err := xlsxtest.SameSpelledOut(files[0], files[2]); err != nil {
			t.Errorf("round %d, %q, held: %v", round, batch, err)
		}
	}
	if mixed < 20 {
		t.Errorf("%d batches had lines of both kinds", mixed)
	}
	t.Logf("%d of both kinds, %d runs begun again", mixed, went)
}

// Writing the workbook name out on each line makes the commands use
// separate editors. The combined run owes the same words and workbook.
func TestSharedEditorAsSeparate(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("Item\tValue\nfirst\t1\nnext\t2\n", "write", file, "Data!A1"); code != 0 {
		t.Fatal(out)
	}
	original := mustRead(t, file)
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, script := range []string{
			"name Data!B2 Label_one\nname Data!A3 Label_two\nname Data!A1 Label_one\nname --list",
			"style Data!A2:B2 bold\nstyle Data!A3:B3 format=0.00\nstyle Data!A2:B3 bold\nstyle --list",
			"style Data!B2 bold\nnote Data!B2 hello --author Bo\nstyle Data!A3:C3 height=22\nnote Data!C4 other --author Li\nnote --list",
			"style Data!D2:E2 merge\nstyle Data!D3:E3 merge\nstyle Data!D2:E2 unmerge",
			"set Data!B2 -9\nstyle Data!B2 bold\nset Data!C3:D4 one --raw\nstyle Data!C3:D4 italic\nread Data",
			"cond Data!A2:B2 '> 5' fill=red\nstyle Data!A2:B3 bold\ncond Data!A3:B3 '> 5' fill=red\ncond Data!A2:B2 '> 5' fill=red\ncond Data --list",
			"validate Data!C2:D2 whole between 1 and 9 --warn\nvalidate Data!C3:D3 whole between 2 and 7 --prompt enter\nvalidate Data!D2:D3 whole between 1 and 10\nvalidate Data --list",
			"note Data!B2 hello --author Bo\nlink Data!A3 https://example.com\nset Data!B3 7\nstyle Data!B3 format=0.00\nread Data",

			"set Data!C2 3\nset Data!A3 text\nset Data!C2 4\nset Data!C4 5\nread Data",
			"style Data!A1 bold\nstyle Data!A2 italic\nstyle Data!A1 bold\nstyle Data!A1 underline\nstyle --list",
			"link Data!A2 https://example.com/x\nlink Data!A3 https://example.com/y\nlink Data!A2 ''\nlink --list",
			"validate Data!B2 whole between 1 and 10\nvalidate Data!B3 whole between 0 and 3\nvalidate Data!B2 whole between 2 and 7\nvalidate Data --list",
			"note Data!A2 hello\nnote Data!A3 before\nnote Data!A2 next\nnote Data!A3 ''\nnote --list",
			"style Data!A1 bold\nnote Data!A2 keep\n" + strings.Repeat("rows insert Data!2\n", 4) + "note --list",
			"note Data!B2 keep\n" + strings.Repeat("cols insert Data!B\n", 4) + "note --list",
			"set Data!C2 =B2*2\nset Data!B2 5\nset Data!B3 9\nread Data",
		} {
			var separate []string
			for _, line := range strings.Split(script, "\n") {
				w := strings.Fields(line)
				i := 1
				if w[0] == "rows" || w[0] == "cols" {
					i++
				}
				separate = append(separate, strings.Join(w[:i], " ")+" "+file+" "+strings.Join(w[i:], " "))
			}
			var want string
			var before []byte
			for i, lines := range []string{strings.Join(separate, "\n"), script} {
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				out, code := runCLI(lines, "do", file)
				if code != 0 {
					t.Fatalf("%s %s: %s", mode, lines, out)
				}
				if i == 0 {
					want = out
					for j, line := range strings.Split(script, "\n") {
						want = strings.ReplaceAll(want, "> "+separate[j]+"\n", "> "+line+"\n")
					}
					before = mustRead(t, file)
				} else {
					if out != want {
						t.Errorf("%s %s: %s, want %s", mode, script, out, want)
					}
					if err := xlsxtest.SameSpelledOut(before, mustRead(t, file)); err != nil {
						t.Errorf("%s %s: %v", mode, script, err)
					}
				}
			}
		}
	}
}
