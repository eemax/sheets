package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/fault"
)

// Commands full of made-up secrets, in the file's name, the sheet, the cells, the formulas
// and the flags: a fault in the middle of each, by a panic that holds more of them, and none
// is in what is said.
func TestFaultReport(t *testing.T) {
	defer fault.Loud(false)()
	dir := filepath.Join(t.TempDir(), "Zsecret client")
	if err := os.Mkdir(dir, 0o755); err != nil {
		t.Fatal(err)
	}
	book, csv := filepath.Join(dir, "Zsecret payroll.xlsx"), filepath.Join(dir, "Zsecret.csv")
	var out, errs bytes.Buffer
	sheets := func(in string, args ...string) int {
		out.Reset()
		errs.Reset()
		return Main(args, strings.NewReader(in), &out, &errs)
	}
	if code := sheets("Zsecret name\tZsecret pay\nZsecret Ann\t987654\nZsecret Bo\t876543\n", "write", book, "Zsecret sheet!A1"); code != 0 {
		t.Fatal(errs.String())
	}
	if err := os.WriteFile(csv, []byte("Zsecret name\nZsecret Ann\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	empty, at := []string{}, 987654
	panics := map[string]func(){
		"text":    func() { panic("row 987654 of Zsecret sheet") },
		"error":   func() { panic(fmt.Errorf("open %s: %w", book, errors.New("Zsecret"))) },
		"runtime": func() { _ = empty[at] },
		"nil":     func() { var a *app; a.batch = true },
	}
	planted := 0
	for _, x := range []struct {
		shape, in string
		args      []string
	}{
		{"sheets set (3 words)", "", []string{"set", book, "Zsecret sheet!C2", "=B2*987654"}},
		{"sheets style (4 words)", "", []string{"style", book, "Zsecret sheet!A1", "bold", "fill=#987654"}},
		{"sheets sort (3 words) --language", "", []string{"sort", book, "Zsecret sheet", "Zsecret pay:desc", "--language", "sv"}},
		{"sheets filter (3 words) --json", "", []string{"filter", book, "Zsecret sheet", "Zsecret pay > 900000", "--json"}},
		{"sheets query (2 words) --with", "", []string{"query", book, `SELECT "Zsecret pay" FROM "Zsecret sheet"`, "--with", "Zsecret=" + csv}},
		{"sheets do (1 word)", "set 'Zsecret sheet!C2' 987654\n", []string{"do", book}},
		{"sheets read (2 words) --limit", "", []string{"read", book, "Zsecret sheet!A1:B3", "--limit=987654"}},
		{"sheets read (2 words)", "", []string{"read", csv, "Zsecret!A1"}},
		{"sheets chart add (2 words) --title --y", "", []string{"chart", "add", book, "Zsecret sheet", "--y", "Zsecret pay", "--title", "Zsecret Ann earns 987654"}},
		{"sheets script (1 word) --eval", "", []string{"script", book, "-e", "function main(w: ExcelScript.Workbook) { return w.getWorksheet('Zsecret sheet')!.getRange('A1').getValue() }"}},
		{"sheets script (1 word) --eval", "", []string{"script", book, "-e", "async function main(w: ExcelScript.Workbook) { return w.getWorksheet('Zsecret sheet')!.getRange('A1').getValue() }"}},
		{"sheets script (1 word) --eval", "", []string{"script", book, "-e", "try { workbook.getWorksheet('Zsecret sheet').getRange('A1').getValue() } catch (e) { console.log(e.message); throw new Error('Zsecret ' + e.message) }"}},
		{"sheets replace (3 words) --dry-run", "", []string{"replace", book, "Zsecret Ann", "Zsecret Eve", "--dry-run"}},
	} {
		for kind, goWrong := range panics {
			// At the first place work begins, and at a later one, if there is.
			for _, nth := range []int32{1, 3, 6} {
				var met atomic.Int32 // work is begun on several goroutines
				back := fault.Meet(func(string) {
					if met.Add(1) == nth {
						goWrong()
					}
				})
				code := sheets(x.in, x.args...)
				back()
				said := errs.String()
				if strings.Contains(out.String(), "index out of range") || strings.Contains(out.String(), "row 987654 of") {
					t.Errorf("%s, %s: the panic's words are in the output:\n%s", x.shape, kind, out.String())
				}
				if met.Load() < nth {
					continue
				}
				planted++
				if code == 0 { // it was caught in work ahead, and the command did without
					continue
				}
				if strings.Contains(strings.ToLower(said), "zsecret") || strings.Contains(said, "987654") || strings.Contains(said, dir) {
					t.Fatalf("%s, %s: a secret is told:\n%s", x.shape, kind, said)
				}
				report := said
				if strings.HasSuffix(x.shape, "--json") {
					var is map[string]string
					if err := json.Unmarshal(errs.Bytes(), &is); err != nil {
						t.Fatalf("%v: %s", err, said)
					}
					report = is["report_at"] + is["report"]
				}
				for _, want := range []string{"command: " + x.shape + "\n", reportTo, "at: internal/", ".go:"} {
					if !strings.Contains(report, want) {
						t.Errorf("%s, %s: no %q in\n%s", x.shape, kind, want, said)
					}
				}
				if kind == "runtime" && !strings.Contains(report, "fault: runtime error: index out of range [N] with length N") {
					t.Errorf("%s", said)
				}
				if testing.Verbose() && planted < 4 {
					t.Log("\n" + said)
				}
			}
		}
	}
	if planted < 20 {
		t.Errorf("only %d faults were planted", planted)
	}
}

// What is no flag or command of sheets is not named.
func TestCommandShape(t *testing.T) {
	for line, want := range map[string]string{
		"--Zsecret":                    "sheets",
		"Zsecret b.xlsx":               "sheets",
		"set b.xlsx --Zsecret=5":       "sheets set",
		"set b.xlsx A1 -- --Zsecret":   "sheets set (3 words)",
		"set b.xlsx A1 -987":           "sheets set (3 words)",
		"script b.xlsx -e Zsecret()":   "sheets script (1 word) --eval",
		"render b.xlsx -o Zsecret.png": "sheets render (1 word) --output",
		"version":                      "sheets version",
	} {
		if got := commandShape(strings.Fields(line)); got != want {
			t.Errorf("%s: %q, want %q", line, got, want)
		}
	}
}

// Of a batch it is still said that nothing was saved.
func TestFaultInBatch(t *testing.T) {
	var out bytes.Buffer
	err := fmt.Errorf("line 2 (set Zsecret): %w; nothing was saved", &fault.Fault{Value: "Zsecret"})
	sayFault(&out, false, []string{"do", "Zsecret.xlsx"}, err, faultOf(err))
	if s := out.String(); !strings.Contains(s, "to mend; nothing was saved. Nothing is sent") || strings.Contains(s, "Zsecret") {
		t.Error(s)
	}
}

// Where the folders it was built in have names of a person's, none is told.
func TestFaultFrames(t *testing.T) {
	stack := "goroutine 1 [running]:\npanic({0x1, 0x2})\n\t/usr/local/go/src/runtime/panic.go:888 +0x1\n" +
		"github.com/eemax/sheets/internal/xlsx.(*pkg).parse(0x1)\n\t/work/Zsecret staff/sheets/internal/xlsx/read.go:458 +0x28d0\n" +
		"github.com/eemax/sheets/internal/grid.Of(...)\n\tC:\\Zsecret staff\\My sheets\\grid.go:12\n" +
		"github.com/eemax/sheets/internal/odd.Of(...)\n\t/work/Zsecret staff/odd\n" +
		"github.com/eemax/sheets/internal/cli.(*app).read(0x1)\n\tgithub.com/eemax/sheets/internal/cli/read.go:7 +0x1d\n"
	want := "internal/xlsx.(*pkg).parse read.go:458|internal/grid.Of grid.go:12|internal/cli.(*app).read read.go:7"
	if got := strings.Join(faultFrames(stack), "|"); got != want {
		t.Errorf("%s", got)
	}
}

// A fault after the save: what was saved is said to the person, beside the report and not in it,
// and one who asked for JSON gets that alone, however they asked.
func TestFaultAfterSave(t *testing.T) {
	defer fault.Loud(false)()
	dir, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	book := filepath.Join(dir, "Zsecret book.xlsx")
	var out, errs bytes.Buffer
	if code := Main([]string{"set", book, "S!A1", "Name"}, strings.NewReader(""), &out, &errs); code != 0 {
		t.Fatal(errs.String())
	}
	for i, flag := range []string{"--json", "--json=true", "--json=false"} {
		errs.Reset()
		code := Main([]string{"set", book, "S!B2", fmt.Sprint(i + 1), flag}, strings.NewReader(""), goesWrong{}, &errs)
		if code != 1 {
			t.Fatalf("%s: exit %d: %s", flag, code, errs.String())
		}
		if flag == "--json=false" {
			if s := errs.String(); !strings.HasPrefix(s, book+" was saved before the failure\nerror: ") || strings.Count(s, "Zsecret") != 1 {
				t.Errorf("%s", s)
			}
			continue
		}
		var is struct {
			Error, Report string
			Saved         []string
		}
		if err := json.Unmarshal(errs.Bytes(), &is); err != nil || len(is.Saved) != 1 || is.Saved[0] != book || is.Error == "" || strings.Contains(is.Report+is.Error, "Zsecret") {
			t.Errorf("%s: %v: %s", flag, err, errs.String())
		}
	}
}

type goesWrong struct{}

func (goesWrong) Write([]byte) (int, error) { panic("Zsecret") }

// What goes wrong in the look for a new version is nobody's concern: the command neither hears
// of it nor waits.
func TestLookFault(t *testing.T) {
	defer fault.Loud(false)()
	met := make(chan string, 1)
	defer fault.Meet(func(place string) { met <- place; panic("Zsecret") })()
	defer func(was time.Duration) { startsWithin = was }(startsWithin)
	startsWithin = time.Minute
	began := time.Now()
	lookBeside([]string{"info"})()
	if took := time.Since(began); len(met) != 1 || took > startsWithin/2 {
		t.Errorf("%d places, %v", len(met), took)
	}
}
