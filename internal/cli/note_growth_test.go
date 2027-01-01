//go:build unix

package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/xlsx"
)

// A note on every row used to make each row re-read every box. Keep the
// edits separate, so a quick clear cannot mask a quadratic sort or move.
func TestGrowthWithNotes(t *testing.T) {
	dir := t.TempDir()
	file := filepath.Join(dir, "book.xlsx")
	check := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	makeBook := func(n int) []byte {
		e, err := xlsx.OpenEditor(filepath.Join(dir, "new.xlsx"), true)
		check(err)
		defer e.Close()
		_, _, err = e.EnsureSheet("Data")
		check(err)
		check(e.Set("Data", 1, 1, input.Parse("Key", false)))
		for i := range n {
			check(e.Set("Data", i+2, 1, input.Parse(fmt.Sprint(n-i), false)))
			check(e.SetNote("Data", i+2, 1, fmt.Sprint(i), "Author"))
		}
		b, err := e.Render()
		check(err)
		return b
	}
	const n = 500
	small, large := makeBook(n), makeBook(4*n)
	for _, cmd := range []string{"sort", "move", "copy", "clear"} {
		t.Run(cmd, func(t *testing.T) {
			took := func(n int, data []byte) time.Duration {
				r := fmt.Sprintf("Data!A2:A%d", n+1)
				args := map[string][]string{
					"sort":  {"sort", file, "Data", "Key"},
					"move":  {"move", file, r, "Data!B2"},
					"copy":  {"copy", file, r, "Data!B2"},
					"clear": {"clear", file, r, "--notes"},
				}[cmd]
				least := time.Hour
				for range 2 {
					if err := os.WriteFile(file, data, 0644); err != nil {
						t.Fatal(err)
					}
					before := used(t)
					if out, code := runCLI("", args...); code != 0 {
						t.Fatalf("exit %d: %.600s", code, out)
					}
					least = min(least, used(t)-before)
				}
				return least
			}
			a, b := took(n, small), took(4*n, large)
			t.Logf("%v and %v for four times as many rows", a, b)
			if b > 6*a {
				t.Errorf("four times as many rows took %.1f times as long", float64(b)/float64(a))
			}
		})
	}
}
