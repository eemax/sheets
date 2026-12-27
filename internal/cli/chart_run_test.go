package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsxtest"
)

// Naming the file on each line asks for separate editors. Compare the
// drawings and their names as well as the diagnostics, even on a refusal.
func TestChartRunAsSeparate(t *testing.T) {
	file := filepath.Join(t.TempDir(), "book.xlsx")
	const start = "write Data!A1 <<END\nTown\tUnits\nHill\t4\nLake\t7\nBay\t2\nEND\nsheet add Board\nsheet add More\n"
	if out, code := runCLI(start, "do", file); code != 0 {
		t.Fatal(out)
	}
	original := mustRead(t, file)
	const adds = `chart add Data --type line --at Board!C2
chart add Data --x Town --y Units --focus Hill
chart add Data --at Board!D4 --title Lake
chart add Data!A1:B4 --size 700x400
chart add Data --at More!B3
chart add Data --at A1
chart add Data --focus Bay
chart add Data!A1:B4 --size 700x400
`
	for _, mode := range []string{"always", "never"} {
		t.Setenv("SHEETS_STREAM", mode)
		for _, trial := range []struct {
			script string
			flag   string
			fails  bool
		}{
			{adds + "chart list", "", false},
			{adds + "chart list", "--json", false},
			{adds + "chart add Data --y Missing", "-q", true},
		} {
			args := []string{"do", file}
			if trial.flag != "" {
				args = append(args, trial.flag)
			}
			var want string
			var saved []byte
			for i, script := range []string{strings.ReplaceAll(trial.script, "chart add ", "chart add book.xlsx "), trial.script} {
				if err := os.WriteFile(file, original, 0600); err != nil {
					t.Fatal(err)
				}
				out, code := runCLI(script, args...)
				if (code != 0) != trial.fails {
					t.Fatalf("%s %s: exit %d: %s", mode, trial.flag, code, out)
				}
				data := mustRead(t, file)
				if trial.fails && (!strings.Contains(out, "Missing") || !bytes.Equal(data, original)) {
					t.Fatalf("refusal: %s", out)
				}
				if i == 0 {
					want = strings.ReplaceAll(out, "chart add book.xlsx ", "chart add ")
					saved = data
					continue
				}
				if out != want {
					t.Errorf("%s %s: %s, want %s", mode, trial.flag, out, want)
				}
				if err := xlsxtest.SameSpelledOut(saved, data); err != nil {
					t.Errorf("%s %s: %v", mode, trial.flag, err)
				}
			}
		}
	}
}
