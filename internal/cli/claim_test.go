package cli

import (
	"bytes"
	"maps"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/fault"
	"github.com/spf13/pflag"
)

// readingForms are the ways to ask a file B something: what only reads never waits for it.
// TestReadingNeverWaits wants one of each command that never saves and of each flag by which
// one that does lists or shows.
var readingForms = []string{"info B", "peek B", "read B", "find B x", "lint B", "diff B C", "diff B", "render B S -o P", "agent-docs", "functions", "skill", "version", "update --check",
	"query B 'SELECT 1'", "check B", "fmt B --check", "fmt --list-presets", "undo B --list", "name B --list", "note B --list", "note B S --list", "link B --list", "filter B S",
	"chart list B", "cond B S --list", "validate B S --list", "style B --list", "style B S!A1 --show", "view B", "view B S", "do B 'read S' info 'note --list'", "do B 'chart list' 'view S'"}

func TestReadingNeverWaits(t *testing.T) {
	var out bytes.Buffer
	dir := t.TempDir()
	at := filepath.Join(dir, "book.xlsx")
	sheets := func(line string) int {
		steps, err := parseScript(line)
		if err != nil {
			t.Fatal(err)
		}
		args := steps[0].args
		for i, a := range args {
			if to, ok := map[string]string{"B": at, "C": at + ".other.xlsx", "P": at + ".png"}[a]; ok {
				args[i] = to
			}
		}
		out.Reset()
		return Main(args, strings.NewReader(""), &out, &out)
	}
	for _, line := range []string{"set B S!A1 Name S!B1 n S!A2 x S!B2 5 S!A3 y S!B3 7", "note B S!A2 look", "set C S!A1 Name"} {
		if code := sheets(line); code != 0 {
			t.Fatalf("%s: %s", line, out.String())
		}
	}
	c, err := claim.Take(at, 0)
	if err != nil {
		t.Fatal(err)
	}
	defer c.Release()
	t.Setenv("SHEETS_WAIT", "0")
	if code := sheets("set B S!A1 5"); code != exitBusy {
		t.Fatalf("set: exit %d: %s", code, out.String())
	}
	was, _ := os.ReadFile(at)
	for _, line := range readingForms {
		if code := sheets(line); code == exitBusy || strings.Contains(out.String(), "unknown flag") {
			t.Errorf("%s: exit %d: %s", line, code, out.String())
		}
	}
	for forms := range maps.Values(sightForms) {
		if code := sheets(forms[0] + " --dry-run"); code == exitBusy {
			t.Errorf("%s --dry-run: %s", forms[0], out.String())
		}
	}
	if is, _ := os.ReadFile(at); !bytes.Equal(is, was) {
		t.Error("the file is not as it was")
	}
	has := func(name, flag string) bool {
		return slices.ContainsFunc(readingForms, func(f string) bool {
			return strings.HasPrefix(f+" ", name+" ") && (flag == "" || strings.Contains(f, " --"+flag))
		})
	}
	for _, cmd := range (&app{}).root().Commands() {
		for _, c := range append(cmd.Commands(), cmd) {
			name := wordsOf(c)
			if writes[name] == nil {
				continue // its commands are what is run
			}
			if !mayWrite(c, []string{at}) && !has(name, "") {
				t.Errorf("%s: say in readingForms how it is asked", name)
			}
			c.LocalNonPersistentFlags().VisitAll(func(f *pflag.Flag) {
				if f.Value.Type() == "bool" && slices.ContainsFunc([]string{"list", "show", "check"}, func(w string) bool { return strings.HasPrefix(f.Name, w) }) && !has(name, f.Name) {
					t.Errorf("%s --%s: say in readingForms how it is asked", name, f.Name)
				}
			})
		}
	}
}

// TestEveryCommandClaims: each command says whether it may save the file it is given.
// That none saves without a claim every other test holds (see unclaimed).
func TestEveryCommandClaims(t *testing.T) {
	var all []string
	for _, c := range (&app{}).root().Commands() {
		if !c.HasSubCommands() {
			all = append(all, wordsOf(c))
		}
		if c.Runnable() && c.HasSubCommands() {
			t.Errorf("%s runs, and has commands under it", c.Name())
		}
		for _, s := range c.Commands() {
			all = append(all, wordsOf(s))
		}
	}
	for _, name := range all {
		if writes[name] == nil {
			t.Errorf("%s: say in writes whether it may save its file", name)
		}
	}
	for name := range writes {
		if !slices.Contains(all, name) {
			t.Errorf("there is no command %s", name)
		}
	}
}

func init() { unclaimed = func(path string) { panic("saved without a claim: " + path) } }

type brokenReport struct{}

func (brokenReport) Write([]byte) (int, error) { panic("report failed") }

func TestFaultReportsSave(t *testing.T) {
	defer fault.Loud(false)()
	file := filepath.Join(t.TempDir(), "book.xlsx")
	for _, args := range [][]string{{"do", file, "set S!A1 old", "set S!A2 1"}, {"set", file, "S!A1", "new"}} {
		var err bytes.Buffer
		code := Main(args, strings.NewReader(""), brokenReport{}, &err)
		_, statErr := os.Stat(file)
		if code != 1 || !strings.Contains(err.String(), "a panic with a string") || strings.Contains(err.String(), "report failed") || strings.Contains(err.String(), "was saved") != (statErr == nil) {
			t.Fatalf("%v: %d %s, stat %v", args, code, err.String(), statErr)
		}
	}
}

func TestBatchChecksLastCommandFirst(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	for _, line := range []string{"unknown", "rows unknown", "undo", "set S!A2 --bogus 3", "note A1 hi --author", "rows insert Data!2 -n foo"} {
		out, code := runCLI("write A1 < missing.csv\nstyle A1 bold\n"+line+"\n", "do", file)
		if code != 1 || !strings.Contains(out, "line 3") || strings.Contains(out, "missing.csv") {
			t.Fatalf("%s: %d %s", line, code, out)
		}
	}
}
