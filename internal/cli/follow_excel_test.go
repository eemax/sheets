package cli

import (
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/scripts/oracle/excel"
)

// notExcels are the lines of testdata/follow where sheets and desktop Excel
// differ, by case ("" for all), and why.
var notExcels = []struct{ name, line, why string }{
	{"", "(workbook) name _xlnm._FilterDatabase ", "Excel keeps its own record of a filter; one that says otherwise is as good"},
	{"more-rows", "Data f ref ", "Excel's own data table loses its first row to two rows put in above it; sheets keeps it whole"},
	{"", "P location ref ", "Excel refreshed the pivot table as it opened the file, which it says fills more cells than its data"},
}

// What names a cell stands after each edit where desktop Excel put it, in both
// editors.
func TestFollowAsExcel(t *testing.T) {
	dir := filepath.Join("..", "xlsx", "testdata", "follow")
	cases, err := os.ReadFile(filepath.Join(dir, "cases.txt"))
	if err != nil {
		t.Fatal(err)
	}
	books := map[bool][]byte{false: mustRead(t, filepath.Join(dir, "before.xlsx")), true: mustRead(t, filepath.Join(dir, "more.xlsx"))}
	t.Setenv("SHEETS_UNDO", "off")
	ran := 0
	for _, block := range strings.Split(string(cases), "\ncase: ")[1:] {
		lines := strings.Split(block, "\n")
		name := strings.TrimSpace(lines[0])
		var cmds [][]string
		for _, l := range lines[1:] {
			if l, ok := strings.CutPrefix(l, "sheets: "); ok {
				var c []string
				if err := json.Unmarshal([]byte(l), &c); err != nil {
					t.Fatal(name, err)
				}
				cmds = append(cmds, c)
			}
		}
		if len(cmds) == 0 {
			continue // recorded to know; sheets refuses it (see TestFollowRefused)
		}
		answer := mustRead(t, filepath.Join(dir, name+".txt"))
		if head, body, _ := strings.Cut(string(answer), "\ndesktop\t"); !strings.HasSuffix(head, fmt.Sprintf("sum\t%x", sha256.Sum256([]byte("desktop\t"+body)))) {
			t.Errorf("%s: an answer is recorded, not edited", name)
		}
		_, after, ok := strings.Cut(string(bytes.TrimSpace(answer)), "\nafter\n")
		if !ok {
			t.Fatalf("%s: no answer", name)
		}
		for _, ed := range []string{"always", "never"} {
			ran++
			t.Run(name+"/"+ed, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", ed)
				p := filepath.Join(t.TempDir(), "book.xlsx")
				writeText(t, p, string(books[strings.HasPrefix(name, "more-")]))
				for _, c := range cmds {
					c = slices.Clone(c)
					c[slices.Index(c, "BOOK")] = p
					if out, code := runCLI("", c...); code != 0 {
						t.Fatal(out)
					}
				}
				got, err := excel.Places(mustRead(t, p))
				if err != nil {
					t.Fatal(err)
				}
				counted := func(ls []string) map[string]int {
					m := map[string]int{}
				next:
					for _, l := range ls {
						for _, x := range notExcels {
							if (x.name == "" || x.name == name) && strings.HasPrefix(l, x.line) {
								continue next
							}
						}
						m[l]++
					}
					return m
				}
				g, w := counted(got), counted(strings.Split(after, "\n"))
				for l, n := range w {
					if g[l] < n {
						t.Errorf("Excel has: %s", l)
					}
				}
				for l, n := range g {
					if w[l] < n {
						t.Errorf("sheets has: %s", l)
					}
				}
			})
		}
	}
	if ran < 20 {
		t.Errorf("only %d ran", ran)
	}
}
