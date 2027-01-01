package cli

import (
	"maps"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/xuri/excelize/v2"
)

// All three values exceed the entry limits. The guard should recognize
// them even after new relationship numbers, note ordering or addresses.
func TestInheritedPackageProblemsFollowEdits(t *testing.T) {
	const sheet = "xl/worksheets/sheet1.xml"
	const rels = "xl/worksheets/_rels/sheet1.xml.rels"
	const comments = "xl/comments1.xml"
	const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	const address = "https://example.org/before"
	file := followBook(t, func(f *excelize.File) error {
		tip := "tip-before"
		if err := f.SetCellHyperLink("Data", "C7", address, "External", excelize.HyperlinkOpts{Tooltip: &tip}); err != nil {
			return err
		}
		for _, cell := range []string{"B3", "B7"} {
			if err := f.AddComment("Data", excelize.Comment{Cell: cell, Text: "note-" + cell, Author: "writer"}); err != nil {
				return err
			}
		}
		return nil
	})
	parts, order := partsOf(t, mustRead(t, file))
	url := "https://example.org/" + strings.Repeat("a", 2100)
	tip := strings.Repeat("t", 300)
	note := strings.Repeat("x", 33000)
	parts[sheet] = strings.Replace(parts[sheet], "tip-before", tip, 1)
	parts[rels] = strings.Replace(parts[rels], address, url, 1)
	parts[comments] = strings.Replace(parts[comments], "note-B7", note, 1)
	data := zipOf(t, parts, order)
	for _, tc := range []struct {
		cmd, home, at string
		copy          bool
	}{
		{"rows insert BOOK Data!2", "Data", "B8", false},
		{"rows delete BOOK Data!3", "Data", "B6", false},
		{"cols insert BOOK Data!A", "Data", "C7", false},
		{"sort BOOK Data!A1:D10 Region:desc", "Data", "B5", false},
		{"move BOOK Data!A3:D7 Data!A13", "Data", "B17", false},
		{"copy BOOK Data!A3:D7 Data!A13", "Data", "B17", true},
		{"sheet copy BOOK Data Other", "Other", "B7", true},
	} {
		t.Run(tc.cmd, func(t *testing.T) {
			bothEditors(t, data, [][]string{strings.Fields(tc.cmd)}, func(t *testing.T, said string, after map[string]string) {
				if !strings.Contains(said, "already had") {
					t.Fatalf("no warning: %.300s", said)
				}
				names := slices.Sorted(maps.Keys(after))
				wb, err := xlsx.ReadBytes(zipOf(t, after, names))
				if err != nil {
					t.Fatal(err)
				}
				check := func(name, cell string) {
					t.Helper()
					r, c, _ := grid.ParseCell(cell)
					sh := wb.Sheet(name)
					if sh == nil {
						t.Fatal("missing", name)
					}
					var hasNote, hasLink bool
					for _, n := range sh.Notes {
						if n.Row == r && n.Col == c && n.Text == note {
							hasNote = true
						}
					}
					for _, l := range sh.Links {
						if l.Row == r && l.Col == c+1 && l.Tooltip == tip && l.URL == url {
							hasLink = true
						}
					}
					if !hasNote || !hasLink {
						t.Errorf("%s!%s: intact note %t, intact link %t", name, cell, hasNote, hasLink)
					}
				}
				check(tc.home, tc.at)
				if tc.copy {
					check("Data", "B7")
				}
			})
		})
	}
	// Copy an owner with a dangling relationship or an unresolved use.
	for _, tc := range []struct{ what, part, end, extra string }{
		{"printer", rels, "</Relationships>", `<Relationship Id="rId99" Type="` + ns + `/printerSettings" Target="../printerSettings/printerSettings1.bin"/>`},
		{"image", rels, "</Relationships>", `<Relationship Id="rId99" Type="` + ns + `/image" Target="NULL"/>`},
		{"reference", sheet, "</worksheet>", `<picture xmlns:r="` + ns + `" r:id="rId77"/>`},
	} {
		t.Run(tc.what, func(t *testing.T) {
			clean, order := partsOf(t, mustRead(t, file))
			clean[tc.part] = strings.Replace(clean[tc.part], tc.end, tc.extra+tc.end, 1)
			bothEditors(t, zipOf(t, clean, order), [][]string{{"sheet", "copy", "BOOK", "Data", "Other"}}, func(t *testing.T, said string, after map[string]string) {
				if !strings.Contains(said, "already had") || !strings.Contains(after["xl/worksheets/sheet2.xml"], "A10") {
					t.Fatalf("copy: %.400s", said)
				}
			})
		})
	}
}
