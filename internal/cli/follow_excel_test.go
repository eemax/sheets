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
// differ, by case, and why; docs/excel-findings.md lists them.
var notExcels = []struct{ name, line, why string }{
	{"more-rows", "Data f ref ", "Excel's own data table loses its first row to two rows put in above it; sheets keeps it whole"},
	{"table-grows", "Data ignoredError sqref ", "Excel dropped them as it made the table, which the edit held here starts from"},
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
			continue // recorded to know: sheets refuses it (TestFollowRefused), or it is in docs/excel-findings.md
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
				book := books[strings.HasPrefix(name, "more-")]
				if name == "table-grows" {
					book = withDataTable(t, book) // Excel made it, which sheets cannot
				}
				writeText(t, p, string(book))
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
						// Excel refreshed the pivot table as it opened the file,
						// which filled more cells than its data does: where it
						// begins is compared, not how far it goes.
						if strings.HasPrefix(l, "P location ref ") {
							l, _, _ = strings.Cut(l, ":")
						}
						for _, x := range notExcels {
							if x.name == name && strings.HasPrefix(l, x.line) {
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

// withDataTable puts an Excel table over Data!A1:D10, as Excel's "Format as
// Table" does.
func withDataTable(t *testing.T, book []byte) []byte {
	t.Helper()
	parts, order := partsOf(t, book)
	put := func(part, before, text string) {
		if !strings.Contains(parts[part], before) {
			t.Fatalf("no %s in %s", before, part)
		}
		parts[part] = strings.Replace(parts[part], before, text+before, 1)
	}
	put("xl/worksheets/sheet1.xml", "<extLst>", `<tableParts count="1"><tablePart r:id="rId77"/></tableParts>`)
	put("xl/worksheets/_rels/sheet1.xml.rels", "</Relationships>", `<Relationship Id="rId77" Type="`+openRel+`table" Target="../tables/table3.xml"/>`)
	put("[Content_Types].xml", "</Types>", `<Override PartName="/xl/tables/table3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`)
	var heads []string
	for i, h := range []string{"K", "Region", "W", "X"} {
		heads = append(heads, fmt.Sprintf(`<tableColumn id="%d" name="%s"/>`, i+1, h))
	}
	parts["xl/tables/table3.xml"] = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="3" name="Table3" displayName="Table3" ref="A1:D10"><autoFilter ref="A1:D10"/><tableColumns count="4">` + strings.Join(heads, "") + `</tableColumns></table>`
	return zipOf(t, parts, append(order, "xl/tables/table3.xml"))
}
