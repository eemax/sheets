package cli

import (
	"bytes"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

func TestAmbiguousAddresses(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("", "set", file, "Stock!A1", "Item", "Stock!B1", "Units", "Stock!A2", "one", "Other!A1", "two", "Away!A1", "three"); code != 0 {
		t.Fatal(out)
	}
	if out, code := runCLI("", "table", "add", file, "Stock!A1:B2", "Items"); code != 0 {
		t.Fatal(out)
	}
	if out, code := runCLI("", "table", "add", file, "Stock!C1:D3", "Prices"); code != 0 {
		t.Fatal(out)
	}
	good := mustRead(t, file)
	const book, rels = "xl/workbook.xml", "xl/_rels/workbook.xml.rels"
	const names = `<definedNames><definedName name="Rate">1</definedName><definedName name="rate" %s>2</definedName></definedNames>`
	const ext = `<extLst><ext xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:timelineCachePivotCaches><pivotCache cacheId="7" r:id="cache"/></x15:timelineCachePivotCaches></ext></extLst></workbook>`
	for _, tc := range []struct{ name, part, old, new, want string }{
		{"duplicate", book, `name="Other"`, `name="Stock"`, "duplicate sheet name"},
		{"case", book, `name="Other"`, `name="ſtock"`, "duplicate sheet name"},
		{"id", book, `sheetId="2"`, `sheetId="01"`, "sheet ID"},
		{"target", rels, "worksheets/sheet2.xml", "worksheets/sheet1.xml", "both point to"},
		{"relationship", rels, "</Relationships>", `<Relationship Id="rId1" Type="test/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`, "duplicate relationship"},
		{"missing relationship", book, "</sheets>", `<sheet name="Lost" sheetId="7" state="veryHidden" r:id="lost"/></sheets>`, "no worksheet part"},
		{"missing attribute", book, "</sheets>", `<sheet name="Lost" sheetId="7" state="veryHidden"/></sheets>`, "no worksheet part"},
		{"name still taken", book, "</sheets>", `<sheet name="stock" sheetId="7" state="veryHidden" r:id=""/></sheets>`, "duplicate sheet name"},
		{"extension", book, "</workbook>", ext, "missing relationship"},
		{"missing cache part", book, "</workbook>", ext, "missing part"},
		{"strict", book, "</workbook>", strings.Replace(ext, `r:id`, `xmlns:q="http://purl.oclc.org/ooxml/officeDocument/relationships" q:id`, 1), "missing relationship"},
		{"other id", book, "</workbook>", strings.Replace(ext, `r:id`, `x15:id`, 1), ""},
		{"zip", "", "", "", "duplicate package part"},
		{"name", book, "</sheets>", "</sheets>" + strings.Replace(names, "%s", "", 1), "duplicate defined name"},
		{"table column", "xl/tables/table1.xml", `name="Units"`, `name="item"`, "duplicate column name"},
		{"table name", book, "</sheets>", `</sheets><definedNames><definedName name="items">1</definedName></definedNames>`, "a table and a defined name"},
		{"contained", "xl/tables/table2.xml", "C1:D3", "A1:B3", "overlap at Stock!A1:B2"},
		{"corner", "xl/tables/table2.xml", "C1:D3", "B2:C4", "overlap at Stock!B2"},
		{"bad scope", book, "</sheets>", "</sheets>" + strings.Replace(names, "%s", `localSheetId="-1"`, 1), "missing sheet"},
		{"local shadows workbook", book, "</sheets>", "</sheets>" + strings.Replace(names, "%s", `localSheetId="1"`, 1), ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			parts, order := partsOf(t, good)
			if tc.name == "missing cache part" {
				parts[rels] = strings.Replace(parts[rels], "</Relationships>", `<Relationship Id="cache" Type="test/pivotCacheDefinition" Target="pivotCache/lost.xml"/></Relationships>`, 1)
			}
			if tc.part == "" {
				order = append(order, "xl/worksheets/sheet2.xml")
			} else {
				if !strings.Contains(parts[tc.part], tc.old) {
					t.Fatal(parts[tc.part])
				}
				parts[tc.part] = strings.Replace(parts[tc.part], tc.old, tc.new, 1)
			}
			data := zipOf(t, parts, order)
			if err := os.WriteFile(file, data, 0600); err != nil {
				t.Fatal(err)
			}
			if tc.want == "" {
				if out, code := runCLI("", "set", file, "Away!B1", "4"); code != 0 {
					t.Fatal(out)
				}
				return
			}
			if tc.name == "duplicate" {
				st := xlsx.NewState(data)
				st.BeginReading()
				if _, err := st.Names(); err == nil || !strings.Contains(err.Error(), tc.want) {
					t.Errorf("ambiguous early read: %v", err)
				}
			}
			for _, cmd := range []string{"read", "info", "check"} {
				out, code := runCLI("", cmd, file, "--json")
				if (code == 1) != (cmd == "check") || !strings.Contains(out, tc.want) || !strings.Contains(out, "Repair a copy") {
					t.Errorf("%s: %d %s", cmd, code, out)
				}
			}
			for _, mode := range []string{"always", "never"} {
				t.Setenv("SHEETS_STREAM", mode)
				for _, args := range [][]string{{"set", file, "Stock!C1", "4"}, {"style", file, "Away!A1", "bold"}, {"check", file, "--fix"}} {
					if out, code := runCLI("", args...); code != 1 || !strings.Contains(out, tc.want) {
						t.Errorf("%s %s: %d %s", mode, args, code, out)
					}
				}
				if !bytes.Equal(mustRead(t, file), data) {
					t.Fatal("file changed")
				}
				if _, err := RunHeld("book.xlsx", xlsx.NewState(data), []HeldStep{{Args: []string{"set", "Away!B1", "4"}}}); err == nil || !strings.Contains(err.Error(), tc.want) {
					t.Errorf("held: %v", err)
				}
			}
		})
	}
}

func TestEmptySheetRelationship(t *testing.T) {
	t.Setenv("SHEETS_UNDO", "off")
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if out, code := runCLI("", "set", file, "Stock!A1", "3"); code != 0 {
		t.Fatal(out)
	}
	parts, order := partsOf(t, mustRead(t, file))
	const book = "xl/workbook.xml"
	parts[book] = strings.Replace(parts[book], "</sheets>", `<sheet name="Module1" sheetId="7" state="veryHidden" r:id=""/></sheets>`, 1)
	data := zipOf(t, parts, order)
	bothEditors(t, data, [][]string{
		{"set", "BOOK", "Stock!A1", "4"},
		{"check", "BOOK"},
	}, func(t *testing.T, _ string, got map[string]string) {
		if !strings.Contains(got[book], `name="Module1"`) || !strings.Contains(got[book], `state="veryHidden"`) || !strings.Contains(got[book], `r:id=""`) {
			t.Fatal(got[book])
		}
		if !strings.Contains(got["xl/worksheets/sheet1.xml"], "<v>4</v>") {
			t.Fatal(got["xl/worksheets/sheet1.xml"])
		}
	})
	writeText(t, file, string(data))
	refuseTabEdits(t, file, "Module1", [][]string{
		{"set", "BOOK", "Module1!A1", "5"},
		{"sheet", "rename", "BOOK", "module1", "Data"},
		{"sheet", "rename", "BOOK", "Stock", "Module1"},
		{"sheet", "copy", "BOOK", "Stock", "Module1"},
		{"sheet", "copy", "BOOK", "Stock", "Module1", "--from", file},
		{"sheet", "show", "BOOK", "Module1"},
	})
}
