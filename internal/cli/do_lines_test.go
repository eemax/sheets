package cli

import (
	"bytes"
	"fmt"
	"math/rand/v2"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/work"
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
	// The first 60 batches already mix both kinds of line over twenty
	// times and include every command. Keep that floor in both runs.
	seen := make(map[string]bool)
	for round := range testwork.Size(150, 60) {
		var batch []string
		for range 3 + pick.IntN(6) {
			batch = append(batch, lines[pick.IntN(len(lines))])
		}
		for _, line := range batch {
			seen[line] = true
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
	for _, line := range lines {
		if !seen[line] {
			t.Errorf("no batch uses %q", line)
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
			"set Data!Z1 =SUM(B2:B9)\nread Data!Z1\nset Data!B2 5\nstyle Data!B2 bold\nset Data!B3 8\nstyle Data!B3 italic\nread Data!Z1",
			"name Data!B2 Tax\nset Data!B2 5\nstyle Data!B2 bold\nset Data!D2 =Tax+1\nstyle Data!D2 italic\nread Data",
			"set Data!B2 2026-01-02\nstyle Data!B2 bold\nset Data!B3 2026-01-03\nstyle Data!B3 italic\nread Data",
			"set Data!C2 =B2+1\nstyle Data!C2 bold\nset Data!C3 =B3+1\nstyle Data!C3 bold\nset Data!B2 8\nread Data",
			"set Data!C2 =B2+1\nstyle Data!C2 bold\nset Data!D2 =C2+1\nstyle Data!D2 bold\nset Data!C2 6\nread Data",
			"set Data!C2 =B2*3\nstyle Data!C2 bold\nset Data!D2 =1/0\nstyle Data!D2 italic\nread Data",
			"set Data!C2 =B2*2\nread Data\nset Data!D2 =C2*2\nstyle Data!D2 bold\nset Data!B2 8\nread Data",
			"set Data!C2 =SUM(B2:B3)\nstyle Data!C2 bold\nset Data!B2:B3 9\nstyle Data!B2:B3 bold\nread Data",
			"name Data!B2 Tax\nset Data!C2 =Tax*2\nstyle Data!C2 bold\nset Data!B2 4\nstyle Data!B2 italic\nread Data",
			"set Data!C2 =B2*3\nset Data!D2 =C2+1\nstyle Data!D2 bold\nset Data!B2 9\nstyle Data!B2 bold\nread Data",
			"style Data!A1 bold\nset Data!C2:C3 =B2+1\nstyle Data!C2:C3 bold\nset Data!B3 12 Data!B2 9\nread Data",
			"style Data!A1 bold\nset Data!B2 8 Data!C2 =B2+1\nstyle Data!C2 italic\nset Data!B3 7 Data!C3 =B3+1\nread Data",
			"set Data!C2 =B2*1000000\nset Data!B2 56789\nstyle Data!C2 format=0.00\nstyle Data!A3 bold\nread Data",
			"set Data!C2 3\nset Data!A3 text\nset Data!C2 4\nset Data!C4 5\nread Data",
			"style Data!A1 bold\nstyle Data!A2 italic\nstyle Data!A1 bold\nstyle Data!A1 underline\nstyle --list",
			"link Data!A2 https://example.com/x\nlink Data!A3 https://example.com/y\nlink Data!A2 ''\nlink --list",
			"validate Data!B2 whole between 1 and 10\nvalidate Data!B3 whole between 0 and 3\nvalidate Data!B2 whole between 2 and 7\nvalidate Data --list",
			"note Data!A2 hello\nnote Data!A3 before\nnote Data!A2 next\nnote Data!A3 ''\nnote --list",
			"style Data!A1 bold\nnote Data!A2 keep\n" + strings.Repeat("rows insert Data!2\n", 4) + "note --list",
			"note Data!B2 keep\n" + strings.Repeat("cols insert Data!B\n", 4) + "note --list",
			"set Data!C2 =B2*2\nset Data!B2 5\nset Data!B3 9\nread Data",
			`set Data!C2:C3 '=INDIRECT("B"&ROW())+1'
set Data!D2:D3 '=INDIRECT("B"&ROW())+2'
set Data!B3 8
read Data`,
			`set Data!C2:C3 '=OFFSET($B$1,ROW()-1,0)+1'
set Data!D2:D3 '=TODAY()-B2'
set Data!B2 8
read Data`,
			`set Data!E2 B3
set Data!C2 =INDIRECT(E2)
set Data!B3 8
read Data`,
			`set Data!C2 '=INDIRECT("B2:B3")'
set Data!C3 8
read Data`,
			`set Data!D2 =C3+1
set Data!C2 '=INDIRECT("B2:B3")'
read Data`,
			`name Data!B2:B3 Items
set Data!D2 =C3+1
set Data!C2 =Items
read Data`,
			`set Data!C2:C3 =B2+3
set Data!D2:D3 '=INDIRECT("B"&ROW())+2'
read Data`,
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

func TestBatchFormulaReports(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("", "set", file, "Data!B2", "1"); code != 0 {
		t.Fatal(out)
	}
	original := mustRead(t, file)
	const lines = "style Data!A1 bold\nset Data!C2 =B2+1\nstyle Data!C2 bold\nset Data!D2 =1/0\nstyle Data!D2 bold\n"
	const script = lines + "set Data!B2 11\nread Data!C2"
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		out, code := runCLI(script, "do", file, "--dry-run", "--json")
		if code != 0 || !strings.Contains(out, `"ref":"Data!C2","value":2`) || !strings.Contains(out, `"ref":"Data!D2","value":"#DIV/0!"`) || !strings.Contains(out, `"values":[12]`) {
			t.Errorf("%s: want intermediate 2, error, then final 12: %s", mode, out)
		}
		out, code = runCLI(script, "do", file, "--dry-run", "-q")
		if code != 0 || !strings.HasPrefix(out, "> set Data!D2 =1/0\n1 formula error: Data!D2 #DIV/0!\n> read Data!C2\n") {
			t.Errorf("%s: quiet output: %s", mode, out)
		}
		out, code = runCLI(lines+"set Data!E2 =2kg", "do", file)
		if code == 0 || !strings.Contains(out, "line 6") || strings.Count(out, "formulas: Data!C2 = 2") != 1 {
			t.Errorf("%s: refusal: %s", mode, out)
		}
		if !bytes.Equal(original, mustRead(t, file)) {
			t.Fatal("a dry run or refused line changed the file")
		}
	}
}

func TestBatchSaveWarnings(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	original := mustRead(t, "../xlsx/testdata/unlike_excel.xlsx")
	const lines = "style Data!D1 bold\nset Data!B8 7\nstyle Data!B8 bold\nset Data!C9 4\nstyle Data!C9 italic"
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		if err := os.WriteFile(file, original, 0600); err != nil {
			t.Fatal(err)
		}
		out, code := runCLI(lines, "do", file)
		if code != 0 || strings.Count(out, "warning: 2 formulas") != 2 || !strings.Contains(out, "Data!B8 ← 7\nwarning:") || !strings.Contains(out, "Data!C9 ← 4\nwarning:") {
			t.Errorf("%s: warning left the line that caused it: %s", mode, out)
		}
	}
}

// One clock even when a line reads a previous result, forcing separate
// saves. Give an attempt exactly the allowance already spent: no sleeps
// or assumptions about how far a particular machine gets in a given time.
func TestBatchCalculationTime(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("", "set", file, "Data!A1", "5", "Data!B1", "=A1*3", "Data!C1", "=42"); code != 0 {
		t.Fatal(out)
	}
	const script = "set Data!A1 9\nread Data!B1\nset Data!D1 =B1+1"
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		timing := make([]xlsx.BatchTime, 1)
		run := func(limit time.Duration) *HeldRun {
			st := xlsx.NewState(mustRead(t, file))
			var got *HeldRun
			var err error
			work.In(work.New(limit), func() {
				got, _, err = runOn("book.xlsx", st, []HeldStep{{Args: []string{"do"}, Input: []byte(script)}}, nil, runKind{timing: timing})
			})
			if err != nil {
				t.Fatal(err)
			}
			return got
		}
		first := run(time.Hour)
		if timing[0].Spent <= 0 || !bytes.Contains(first.Said[0], []byte("Data!D1 = 28")) {
			t.Fatalf("%s: clock %v, first run: %s", mode, timing, first.Said)
		}
		second := run(timing[0].Spent)
		if !bytes.Contains(second.Said[0], []byte("not computed in the time allowed")) {
			t.Fatalf("%s: expected no time left: %s", mode, second.Said)
		}
		wb, err := second.After.Grid()
		if err != nil {
			t.Fatal(err)
		}
		sh := wb.Sheet("Data")
		if !wb.Late || !sh.Get(1, 2).Pending || !sh.Get(1, 4).Pending || sh.Get(1, 3).Num != 42 {
			t.Fatalf("%s: late=%v, affected, independent and new: %+v %+v %+v", mode, wb.Late, sh.Get(1, 2), sh.Get(1, 3), sh.Get(1, 4))
		}
	}
}
