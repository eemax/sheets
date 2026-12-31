package cli

import (
	"path/filepath"
	"strings"
	"testing"
)

// The rectangle is almost 17 billion cells. The sum includes an edited
// cell far beyond the row's old width. Reading in column order loses 3.
func TestWholeColumnsToTheFarCorner(t *testing.T) {
	for _, mode := range []string{"always", "never"} {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			f := filepath.Join(t.TempDir(), "corners.xlsx")
			run := func(args ...string) string {
				t.Helper()
				out, code := runCLI("", append([]string{args[0], f}, args[1:]...)...)
				if code != 0 {
					t.Fatal(out)
				}
				return out
			}
			run("set", "S!A1", "1", "C1", "1e+20", "D1", "-1e+20", "C2", "3", "XFD1048576", "5")
			run("set", "S!B2", "=SUM(C:XFD)", "XFD1", "2", "C3", "=A1+1")
			if out := run("read", "S!B2", "--format", "tsv"); strings.TrimSpace(out) != "12" {
				t.Fatalf("sum: %s", out)
			}
			run("set", "S!XFD1048576", "8")
			if out := run("read", "S!B2", "--format", "tsv"); strings.TrimSpace(out) != "15" {
				t.Fatalf("after edit: %s", out)
			}
		})
	}
}
