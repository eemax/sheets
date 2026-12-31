package cli

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

// B2 is unlocked on both sheets, but only Rows allows formatting.
func TestProtectionOfUnlockedStyle(t *testing.T) {
	src := mustRead(t, filepath.Join("..", "xlsx", "testdata", "protected.xlsx"))
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			book := filepath.Join(t.TempDir(), "book.xlsx")
			if err := os.WriteFile(book, src, 0600); err != nil {
				t.Fatal(err)
			}
			for _, sheet := range []string{"Plan", "Rows"} {
				out, code := runCLI("", "style", book, sheet+"!B2", "bold")
				if code != 0 || strings.Contains(out, "is protected") != (sheet == "Plan") ||
					sheet == "Plan" && !strings.Contains(out, "cells may not be formatted") {
					t.Errorf("%s: %s", sheet, out)
				}
			}
		})
	}
}

// Data already has a note, a link, validation and conditional formats. Moving
// them with the rows is allowed; changing any of them directly is not.
func TestProtectionInBatches(t *testing.T) {
	book := filepath.Join(t.TempDir(), "data.xlsx")
	makeBook := func(how, allow string) []byte {
		t.Helper()
		if err := os.WriteFile(book, sightBook(t, how), 0600); err != nil {
			t.Fatal(err)
		}
		rewritePart(t, book, "xl/worksheets/sheet1.xml", func(b []byte) []byte {
			const protection = `<sheetProtection sheet="1" insertRows="0" insertColumns="0" sort="0" `
			const open = `/><protectedRanges><protectedRange name="Entry" sqref="A1:E9"/></protectedRanges>`
			return bytes.Replace(b, []byte("</sheetData>"), []byte("</sheetData>"+protection+allow+open), 1)
		})
		return mustRead(t, book)
	}
	denied := makeBook("", `objects="1"`)
	allowed := makeBook("folded", `formatCells="0" insertHyperlinks="0"`)
	for _, editor := range []string{"always", "never"} {
		t.Run(editor, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", editor)
			check := func(data []byte, want string, steps ...string) {
				t.Helper()
				if err := os.WriteFile(book, data, 0600); err != nil {
					t.Fatal(err)
				}
				out, code := runCLI("", append([]string{"do", book, "--json"}, steps...)...)
				var obj struct{ Warnings []string }
				if code != 0 || json.Unmarshal([]byte(out), &obj) != nil {
					t.Fatalf("%q: %s", steps, out)
				}
				const prefix = "Data is protected, and Excel would refuse this edit: "
				var warnings []string
				for _, w := range obj.Warnings {
					if strings.HasPrefix(w, prefix) {
						warnings = append(warnings, strings.TrimPrefix(w, prefix))
					}
				}
				if got := strings.Join(warnings, "\n"); got != want {
					t.Errorf("%q: want %q; got %q", steps, want, got)
				}
			}
			const both = "columns may not be formatted, hidden or shown; notes may not be changed"
			for _, move := range []string{"rows insert Data!2", "cols insert Data!B", "sort Data!A2:E9 C:desc"} {
				check(denied, "", move)
				check(denied, both, move, "note Data!B2 edited", "view Data --hide D")
				check(denied, both, "note Data!B2 edited", "view Data --hide D", move)
			}
			check(denied, "cells may not be formatted", "rows insert Data!2", "style Data!B2 bold")
			check(denied, "hyperlinks may not be changed", "rows insert Data!2", "link Data!B3 https://example.com")
			check(denied, "validation rules may not be changed", "rows insert Data!2", "validate Data!B3 list X,Y")
			check(denied, "rows may not be formatted, hidden or shown", "rows insert Data!2", "view Data --hide 3")
			check(denied, "groups may not be changed", "rows insert Data!2", "rows group Data!4:5")
			check(denied, "conditional formats may not be changed", "rows insert Data!2", "cond Data!C3:C6 bars")
			check(denied, "columns may not be formatted, hidden or shown", "rows insert Data!2", "style Data!B3 width=22")
			check(denied, "notes may not be changed", "rows insert Data!2", "note Data!A4 updated")
			check(allowed, "", "rows insert Data!2", "style Data!B3 bold", "note Data!C4 edited", "link Data!B5 https://example.com")
		})
	}
}
