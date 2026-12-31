package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/words"
)

// The sheet locks and the workbook's lock are independent. Use a range
// open to all to exercise restrictions other than writing locked cells.
func TestProtectionOfEdits(t *testing.T) {
	book := filepath.Join(t.TempDir(), "protected.xlsx")
	data := sightBook(t, "")
	makeBook := func(permissions string) []byte {
		t.Helper()
		if err := os.WriteFile(book, data, 0600); err != nil {
			t.Fatal(err)
		}
		rewritePart(t, book, "xl/workbook.xml", func(b []byte) []byte {
			return bytes.Replace(b, []byte("<bookViews"), []byte(`<workbookProtection lockStructure="1"/><bookViews`), 1)
		})
		for _, part := range []string{"xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"} {
			rewritePart(t, book, part, func(b []byte) []byte {
				const rows = "</sheetData>"
				return bytes.Replace(b, []byte(rows), []byte(rows+`<sheetProtection sheet="true" `+permissions+`/><protectedRanges><protectedRange name="Entry" sqref="A1:E9"/></protectedRanges>`), 1)
			})
		}
		return mustRead(t, book)
	}
	denied := makeBook(`objects="1"`)
	allowed := makeBook(`autoFilter="0" sort="false" formatRows="0" formatColumns="0" insertHyperlinks="0"`)
	onlyFilter := makeBook(`autoFilter="false"`)
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			test := func(b []byte, line, want string) {
				t.Helper()
				if err := os.WriteFile(book, b, 0600); err != nil {
					t.Fatal(err)
				}
				args, err := words.Texts(line)
				if err != nil {
					t.Fatal(err)
				}
				args[slices.Index(args, "B")] = book
				out, code := runCLI("", args...)
				if code != 0 {
					t.Fatalf("%s: %s", line, out)
				}
				if slices.Contains(args, "--json") {
					var obj struct{ Warnings []string }
					if err := json.Unmarshal([]byte(out), &obj); err != nil {
						t.Fatalf("%s: %v: %s", line, err, out)
					}
					out = strings.Join(obj.Warnings, "\n")
				}
				if n := strings.Count(out, "Excel would refuse this edit"); want == "" && n != 0 || want != "" && (n != 1 || !strings.Contains(out, want)) {
					t.Errorf("%s: want protection warning %q, got %s", line, want, out)
				}
			}
			for _, line := range []string{
				"sheet delete B Deals --json", "sheet add B More", "sheet copy B Deals Copy", "sheet move B Data --last",
				"sheet rename B Data Budget", "sheet hide B Deals", "sheet show B Away", "view B Data --tab red",
				`script B -e 'workbook.getWorksheet("Deals").delete()'`,
			} {
				test(denied, line, "workbook structure is protected")
			}
			test(denied, "view B Data --zoom 125", "")
			test(denied, "set B Data!B2 New", "")
			test(denied, "set B Away!C4 9", "")
			test(denied, "set B NewTab!A1 8", "workbook structure is protected")
			test(denied, "filter B Data 'Units > 40' --json", "filter buttons")
			filtered := mustRead(t, book)
			test(filtered, "filter B Data --clear", "filtering")
			test(filtered, "filter B Data --off", "filter buttons")
			test(filtered, "set B Data!C2 70", "")
			test(mustRead(t, book), "filter B Data --reapply", "filtering")
			test(onlyFilter, "filter B Data 'Units > 40'", "filter buttons")
			test(mustRead(t, book), "set B Data!C2 70", "")
			stale := mustRead(t, book)
			test(stale, "filter B Data --reapply", "")
			test(stale, "view B Data --hide 5", "rows may not")
			test(denied, "filter B Data 'Units > 40' --dry-run", "filter buttons")
			test(denied, `script B -e 'const s=workbook.getWorksheet("Data");s.getAutoFilter().apply(s.getRange("A1:E9"),1,{filterOn:"Values",values:["Open"]})'`, "filter buttons")
			test(denied, "do B -q 'filter Deals State=Open' 'filter Deals State=Shut'", "filtering")
			for _, c := range []struct{ line, reason string }{
				{"filter B Deals State=Shut", "filtering"},
				{"view B Data --hide 4", "rows may not"},
				{"view B Data --hide A:B", "columns may not"},
				{"style B Data!A2 height=40", "rows may not"},
				{"style B Data!B2 width=22", "columns may not"},
				{"sort B Data!A2:E9 C:desc", "sorting"},
				{"link B Data!B3 https://example.com", "hyperlinks"},
				{"note B Data!A3 edited", "notes"},
				{"chart add B Data!A1:C9 --type bar --at H2", "charts"},
			} {
				test(denied, c.line, c.reason)
				test(allowed, c.line, "")
			}
			test(denied, "chart add B Data!A1:C9 --type bar --at H2 --json", "charts")
			chart := mustRead(t, book)
			test(chart, "sheet rename B Data Budget", "workbook structure is protected")
			test(chart, "chart set B Data!H2 --title Price", "charts")
			test(chart, "chart delete B Data!H2", "charts")
			test(allowed, "filter B Data State=Open", "filter buttons")
			test(denied, "rows group B Data!2:5", "groups")
			test(denied, "cols group B Data!B:C", "groups")
			test(denied, "validate B Data!B2:B6 whole between 1 and 900", "validation rules")
			test(denied, "cond B Data!C2:C6 '> 3' fill=#12AB34", "conditional formats")
			test(denied, "table style B Deals TableStyleLight9", "tables")
			test(denied, "table add B Data!A1:C9 --name More", "tables")
		})
	}
}
