//go:build unix

package cli

import (
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"
)

// One feature per row, as a generator writing the rows in turn might do.
// Build the parts directly: a setter that reads all its predecessors would
// make the setup itself quadratic.
func carryBook(t *testing.T, kind string, n int) []byte {
	t.Helper()
	parts, order := partsOf(t, modeBook(t, "", "", ""))
	const relNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	var rows, tail, rels strings.Builder
	fmt.Fprintf(&rows, `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="%s"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Key</t></is></c><c r="B1" t="inlineStr"><is><t>Kind</t></is></c></row>`, relNS)
	for i := 2; i <= n+1; i++ {
		fmt.Fprintf(&rows, `<row r="%d"><c r="A%d"><v>%d</v></c>`, i, i, n+2-i)
		if kind != "merges" {
			fmt.Fprintf(&rows, `<c r="B%d" t="inlineStr"><is><t>yes</t></is></c>`, i)
		}
		rows.WriteString("</row>")
		switch kind {
		case "links":
			fmt.Fprintf(&tail, `<hyperlink ref="B%d" r:id="rId%d"/>`, i, i)
			fmt.Fprintf(&rels, `<Relationship Id="rId%d" Type="%s/hyperlink" Target="https://example.org/%d" TargetMode="External"/>`, i, relNS, i)
		case "formats":
			fmt.Fprintf(&tail, `<conditionalFormatting sqref="B%d"><cfRule type="expression" priority="%d"><formula>A%d&gt;1</formula></cfRule></conditionalFormatting>`, i, i, i)
		case "dropdowns":
			fmt.Fprintf(&tail, `<dataValidation sqref="B%d" type="list" showErrorMessage="1"><formula1>"yes,no,%d"</formula1></dataValidation>`, i, i)
		case "merges":
			fmt.Fprintf(&tail, `<mergeCell ref="A%d:B%d"/>`, i, i)
		}
	}
	after := tail.String()
	switch kind {
	case "links":
		after = "<hyperlinks>" + after + "</hyperlinks>"
		const rel = "xl/worksheets/_rels/sheet1.xml.rels"
		parts[rel] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + rels.String() + "</Relationships>"
		order = append(order, rel)
	case "merges", "dropdowns":
		tag := "mergeCells"
		if kind == "dropdowns" {
			tag = "dataValidations"
		}
		after = fmt.Sprintf(`<%s count="%d">%s</%s>`, tag, n, after, tag)
	}
	parts["xl/worksheets/sheet1.xml"] = rows.String() + "</sheetData>" + after + "</worksheet>"
	return zipOf(t, parts, order)
}

func TestGrowthCarryingRows(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	for _, kind := range []string{"links", "formats", "dropdowns", "merges"} {
		t.Run(kind, func(t *testing.T) {
			const n = 320
			small, large := carryBook(t, kind, n), carryBook(t, kind, 4*n)
			cmds := []string{"sort", "copy", "move"}
			if kind == "merges" {
				cmds = []string{"table"}
			}
			for _, cmd := range cmds {
				t.Run(cmd, func(t *testing.T) {
					took := func(n int, data []byte) time.Duration {
						r := fmt.Sprintf("Sheet1!A2:B%d", n+1)
						args := map[string][]string{
							"sort":  {"sort", file, "Sheet1", "Key"},
							"copy":  {"copy", file, r, "Sheet1!D2"},
							"move":  {"move", file, r, "Sheet1!D2"},
							"table": {"table", "add", file, fmt.Sprintf("Sheet1!A1:B%d", n+1)},
						}[cmd]
						least := time.Hour
						for range 2 {
							if err := os.WriteFile(file, data, 0644); err != nil {
								t.Fatal(err)
							}
							runtime.GC()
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
		})
	}
}
