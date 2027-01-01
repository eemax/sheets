package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
	"golang.org/x/text/encoding/unicode"
)

func TestIntegrityOfBooks(t *testing.T) {
	for _, f := range allBooks(t) {
		b, err := os.ReadFile(f)
		if err != nil {
			t.Fatal(err)
		}
		o, err := openPackage(b)
		if err == nil {
			err = o.integrity()
		}
		if base := filepath.Base(f); base == "xml-malformed.xlsx" || base == "xml-attribute-twice.xlsx" || base == "xml-prefix-unbound.xlsx" {
			if err == nil {
				t.Errorf("accepted %s", f)
			}
			continue
		}
		if err != nil {
			t.Errorf("%s: %v", f, err)
		}
	}
}

func TestPackageBeforeReplacement(t *testing.T) {
	original, err := os.ReadFile("testdata/kinds_xlsxwriter.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(t.TempDir(), "kept.xlsx")
	if err := os.WriteFile(file, original, 0600); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct{ part, old, replacement, why string }{
		{"xl/worksheets/sheet1.xml", "<sheetData>", `<sheetData><z:x/>`, "undeclared"},
		{"xl/worksheets/sheet1.xml", "<sheetData>", `<sheetData><x xmlns:q="` + docRelNS + `" q:embed="nothing"/>`, "missing relationship"},
		{"xl/theme/theme1.xml", "</a:theme>", "</a:theme><oops/>", "multiple XML roots"},
		{"xl/_rels/workbook.xml.rels", "theme/theme1.xml", "theme/gone.xml", "missing part"},
		{typesFile, `PartName="/xl/worksheets/sheet1.xml"`, `PartName="/xl/worksheets/no.xml"`, "worksheet content type"},
		{typesFile, "</Types>", `<Default Extension="xml" ContentType="application/xml"/></Types>`, "repeated content type"},
		{typesFile, `Extension="rels"`, `Extension="foo"`, "content type"},
		{"_rels/.rels", "/officeDocument\"", "/other\"", "missing workbook"},
	} {
		t.Run(tc.why, func(t *testing.T) {
			bad := patchZip(t, original, tc.part, func(s string) string { return strings.Replace(s, tc.old, tc.replacement, 1) })
			if err := WriteFile(file, bad); err == nil || !strings.Contains(err.Error(), tc.why) {
				t.Errorf("save: %v", err)
			}
			if got, err := os.ReadFile(file); err != nil || !bytes.Equal(got, original) {
				t.Fatalf("file changed: %v", err)
			}
			if res, err := CheckResults(file, bad, CheckOptions{}); err == nil && res.FixError == "" && len(res.PackageProblems) == 0 {
				t.Errorf("check: %s", res.FixError)
			}
		})
	}
}

func TestNamespaces(t *testing.T) {
	for _, text := range []string{`<a xmlns:p="here"><p:b p:c="1"/></a>`, `<a><!--!--><x xmlns:q="u" q:b="2"/><b xml:space="preserve"/></a>`} {
		if err := checkXML([]byte(text), nil); err != nil {
			t.Error(err)
		}
	}
	for _, text := range []string{`<?xml version="1.0"?><?xml version="1.0"?><r/>`, `<a><b xmlns:p="u"/><p:c/></a>`, `<a><!--!--><b z:c="1"/></a>`, `<a xmlns:p="u" xmlns:q="u" p:a="1" q:a="2"/>`, `<a>ok</a>oops`, `<a><x></a>`, `<a>`, `<a/><b/>`, `<a><a a="a" a="b"/></a>`} {
		if err := checkXML([]byte(text), nil); err == nil {
			t.Error(text)
		}
	}
}

func TestEmbeddedXMLChecked(t *testing.T) {
	for _, text := range []string{
		`<?xml version="1.1"?><a><p:b/></a>`,
		`<!DOCTYPE r [<!ENTITY e "x">]><r>&missing;</r>`,
		asUTF16(t, "<r></wrong>", unicode.LittleEndian),
	} {
		if err := checkPayloadXML([]byte(text), nil); err == nil {
			t.Errorf("accepted %q", text)
		}
	}
}

func BenchmarkVerifySave(b *testing.B) {
	f := excelize.NewFile()
	defer f.Close()
	w, err := f.NewStreamWriter("Sheet1")
	if err != nil {
		b.Fatal(err)
	}
	for i := 1; i <= 200000; i++ {
		if err := w.SetRow(fmt.Sprint("A", i), []any{i, "item", i % 51, i % 8}); err != nil {
			b.Fatal(err)
		}
	}
	if err := w.Flush(); err != nil {
		b.Fatal(err)
	}
	book, err := f.WriteToBuffer()
	if err != nil {
		b.Fatal(err)
	}
	b.SetBytes(int64(book.Len()))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if err := verifySave(book.Bytes()); err != nil {
			b.Fatal(err)
		}
	}
}

// SHEETS_VERIFY_EDITS=1 go test ./internal/xlsx -run TestIntegrityAfterEdits -v
// Check the editor outputs even where the save guard would stop them.
func TestIntegrityAfterEdits(t *testing.T) {
	if os.Getenv("SHEETS_VERIFY_EDITS") == "" {
		t.Skip("workbook sweep")
	}
	r := grid.Range{R1: 2, C1: 1, R2: 4, C2: 2}
	dst := grid.Range{R1: 8, C1: 7, R2: 8, C2: 7}
	edits := []string{"set", "row+", "row-", "col+", "col-", "note", "rename", "sheet copy", "sort", "move", "copy", "clear", "table"}
	for _, mode := range []string{"auto", "full"} {
		counts := map[string]int{}
		for _, file := range allBooks(t) {
			b, err := os.ReadFile(file)
			if err != nil {
				t.Fatal(err)
			}
			if err := verifySave(b); err != nil {
				continue
			}
			// A list source is edited directly in a package, independently
			// of the two editors. Try the first list on each sheet.
			if mode == "auto" {
				fs, _, _ := FeaturesWithin(b, -1)
				seen := map[string]bool{}
				for _, f := range fs {
					if f.Kind != FeatureValidation || f.Type != "list" || seen[f.Sheet] {
						continue
					}
					seen[f.Sheet] = true
					_, err := SetSource(file, f.Sheet, rng("A1:XFD1048576"), "=$A$1:$A$3", true)
					if err == nil {
						counts["list source"]++
					} else if strings.Contains(err.Error(), "cannot be read back") {
						t.Errorf("list source %s: %v", file, err)
					}
				}
			}
			for _, kind := range edits {
				func() {
					a, err := OpenAuto("test.xlsx", b)
					if err != nil {
						return
					}
					defer a.Close()
					if mode == "full" {
						if _, err := a.full(); err != nil {
							return
						}
					}
					if len(a.Workbook().Sheets) == 0 {
						return
					}
					s := a.Workbook().Sheets[0].Name
					switch kind {
					case "set":
						err = a.Set(s, 2, 1, input.Parse("8", false))
					case "row+":
						err = a.InsertRows(s, 2, 1)
					case "row-":
						err = a.DeleteRows(s, 2, 2)
					case "col+":
						err = a.InsertCols(s, 2, 1)
					case "col-":
						err = a.DeleteCols(s, 2, 2)
					case "note":
						err = a.SetNote(s, 2, 1, "new note", "writer")
					case "rename":
						err = a.RenameSheet(s, "Renamed")
					case "sheet copy":
						_, err = a.CopySheet(s, "Duplicate")
					case "sort":
						_, err = a.SortRange(s, r, []SortKey{{Col: 1, Desc: true}})
					case "move":
						_, err = a.MoveRange(s, r, s, dst)
					case "copy":
						_, err = a.CopyRange(s, r, s, dst, CopyOptions{})
					case "table":
						at := rng("A1:B4")
						for _, sh := range a.Workbook().Sheets {
							if sh.Filter.R1 > 0 {
								s, at = sh.Name, sh.Filter
								break
							}
						}
						_, err = a.AddTable(s, at, TableOptions{Name: "NewData"})
					case "clear":
						_, err = a.ClearRange(s, r, ClearWhat{Contents: true, Notes: true, Links: true, Formats: true})
					}
					if err != nil {
						return
					}
					out, err := a.Render()
					if err != nil {
						return
					}
					if _, _, err := Guard(b, out); err != nil && strings.Contains(err.Error(), "cannot be read back") {
						t.Errorf("%s %s %s: %v", mode, kind, file, err)
						return
					}
					counts[kind]++
				}()
			}
		}
		t.Log(mode, counts)
	}
}

func TestUnsupportedLayouts(t *testing.T) {
	src, err := os.ReadFile("testdata/kinds_xlsxwriter.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	for _, why := range []string{"Strict Open XML", "book/workbook.xml"} {
		zr, err := zip.NewReader(bytes.NewReader(src), int64(len(src)))
		if err != nil {
			t.Fatal(err)
		}
		var dst bytes.Buffer
		w := zip.NewWriter(&dst)
		for _, f := range zr.File {
			name, part := f.Name, inflate(f)
			if why == "Strict Open XML" {
				for _, ns := range []string{"spreadsheetml", "officeDocument", "drawingml"} {
					part = bytes.ReplaceAll(part, []byte("http://schemas.openxmlformats.org/"+ns+"/2006/"), []byte("http://purl.oclc.org/ooxml/"+ns+"/"))
				}
			} else {
				name = strings.Replace(name, "xl/", "book/", 1)
				part = bytes.ReplaceAll(part, []byte("xl/"), []byte("book/"))
			}
			out, err := w.Create(name)
			if err != nil {
				t.Fatal(err)
			}
			if _, err = out.Write(part); err != nil {
				t.Fatal(err)
			}
		}
		if err := w.Close(); err != nil {
			t.Fatal(err)
		}
		wb, err := ReadBytes(dst.Bytes())
		if err != nil || Damage(wb) != nil || len(wb.Sheets) == 0 {
			t.Fatalf("read: %v, %+v", err, wb)
		}
		for _, full := range []bool{true, false} {
			var err error
			if full {
				_, err = OpenEditorData("book.xlsx", dst.Bytes())
			} else {
				_, err = OpenAuto("book.xlsx", dst.Bytes())
			}
			if err == nil || !strings.Contains(err.Error(), why) || !strings.Contains(err.Error(), "Save a copy") {
				t.Errorf("%s full=%v: %v", why, full, err)
			}
		}
	}
}

func TestSavedLimits(t *testing.T) {
	firstLimit := func(b []byte, typ string) (err error) {
		partLimits(b, typ, func(e error) {
			if err == nil {
				err = e
			}
		})
		return
	}

	const ns = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	for _, tc := range []struct{ typ, prefix, suffix string }{
		{"sharedStrings", "<sst><si>", "</si></sst>"},
		{"comments", "<comments><commentList><comment><text>", "</text></comment></commentList></comments>"},
	} {
		// Count the two runs together, but not the pronunciation guide.
		for _, n := range []int{32767, 32768} {
			b := tc.prefix + "<r><t>" + strings.Repeat("x", n-2) + "</t></r><r><t>🐋</t></r><rPh><t>guide</t></rPh>" + tc.suffix
			if err := firstLimit([]byte(b), ns+tc.typ+"+xml"); (err == nil) != (n == 32767) {
				t.Errorf("%s %d: %v", tc.typ, n, err)
			}
		}
	}
	b := []byte(`<worksheet><sheetData/><hyperlinks><hyperlink ref="A1" tooltip="` + strings.Repeat("x", 256) + `"/></hyperlinks></worksheet>`)
	if err := firstLimit(b, ns+"worksheet+xml"); err == nil {
		t.Error("long link tip accepted")
	}
}

// A rule can have its formula within a second tag. Edits must preserve
// that wrapper as well as the namespace it came from.
func TestExtendedListSource(t *testing.T) {
	file := fixture(t, "against_before.xlsx")
	out, err := SetSource(file, "Data", rng("A2:A6"), "=Summary!$D$2:$D$7", false)
	must(t, err)
	if len(out.Rules) != 1 || out.Rules[0].Was != "Summary!$D$2:$D$6" ||
		!strings.Contains(sheetXML(t, file, "xl/worksheets/sheet1.xml"), "<x14:formula1><xm:f>Summary!$D$2:$D$7</xm:f></x14:formula1>") {
		t.Fatalf("changed more than the formula: %+v", out.Rules)
	}
}

func TestFilterNamespacesInNewTable(t *testing.T) {
	file := fixture(t, "follow/before.xlsx")
	change(t, file, func(e *Editor) {
		_, err := e.AddTable("Fil", rng("A1:D10"), TableOptions{Name: "NewData"})
		must(t, err)
	})
	part := sheetXML(t, file, "xl/tables/table3.xml")
	if !strings.Contains(part, "xr:uid=") || !strings.Contains(part, "xmlns:xr=") || !strings.Contains(part, `<filter val="3"`) {
		t.Fatal(part)
	}
	must(t, checkXML([]byte(part), nil))
}

// An inherited package problem must neither veto an unrelated edit nor
// hide a new problem, even a second problem in the same part.
func TestInheritedPackageProblems(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetCellValue("Sheet1", "A1", "hello"))
	must(t, f.AddComment("Sheet1", excelize.Comment{Cell: "A1", Author: "writer", Text: "hello"}))
	must(t, f.SetCellHyperLink("Sheet1", "A1", "https://example.org", "External"))
	buf, err := f.WriteToBuffer()
	must(t, err)
	src := buf.Bytes()
	const rel = "xl/worksheets/_rels/sheet1.xml.rels"
	const vml = "xl/drawings/vmlDrawing1.vml"
	for _, tc := range []struct{ name, part, old, new string }{
		{"app", "docProps/app.xml", "", ""},
		{"core", "docProps/core.xml", "", ""},
		{"NULL", rel, "</Relationships>", `<Relationship Id="img" Type="` + docRelNS + `/image" Target="../NULL"/></Relationships>`},
		{"printer", rel, "</Relationships>", `<Relationship Id="print" Type="` + docRelNS + `/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>`},
		{"default", typesFile, "</Types>", `<Default Extension="xml" ContentType="application/xml"/></Types>`},
		{"override", typesFile, "</Types>", `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`},
		{"png", "xl/media/missing.png", "", "image"},
		{"stray", ".DS_Store", "", "stray"},
		{"trash", "[trash]/0000.dat", "", "trash"},
		{"payload", "customXml/item1.xml", "", "plain text"},
		{"payload-rel", "customXml/item1.xml", "", `<x xmlns:r="` + docRelNS + `" r:id="alien"/>`},
		{"link", rel, "https://example.org", "https://example.org/" + strings.Repeat("a", 2100)},
		{"br", vml, "</div>", "<br></div>"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var b []byte
			switch {
			case tc.old != "":
				b = patchZip(t, src, tc.part, func(x string) string {
					if !strings.Contains(x, tc.old) {
						t.Fatalf("fixture lacks %s", tc.old)
					}
					return strings.Replace(x, tc.old, tc.new, 1)
				})
			case tc.new == "":
				b, err = repackParts(src, map[string][]byte{strings.ToLower(tc.part): nil}, true)
				must(t, err)
			default:
				file := filepath.Join(t.TempDir(), "book.xlsx")
				must(t, os.WriteFile(file, src, 0600))
				addPart(t, file, tc.part, tc.new)
				b, err = os.ReadFile(file)
				must(t, err)
			}
			if tc.name == "br" {
				must(t, verifySave(b))
			} else if verifySave(b) == nil {
				t.Fatal("missing problem in fixture")
			}
			if tc.name == "NULL" || tc.name == "default" || tc.name == "override" {
				got, err := CheckResults("input.xlsx", b, CheckOptions{})
				must(t, err)
				if len(got.PackageProblems) == 0 || len(got.PackageLeft) != 0 || got.Data == nil {
					t.Fatalf("fix: %v -> %v (%v)", got.PackageProblems, got.PackageLeft, got.FixError)
				}
				must(t, verifySave(got.Data))
			}
			for _, full := range []bool{false, true} {
				a, err := OpenAuto("book.xlsx", b)
				must(t, err)
				defer a.Close()
				if full {
					_, err = a.full()
					must(t, err)
				}
				must(t, a.Set("Sheet1", 9, 4, input.Parse("77", false)))
				out, err := a.Render()
				must(t, err)
				saved, note, err := Guard(b, out)
				must(t, err)
				if verifySave(saved) != nil && note == "" {
					t.Error("no warning")
				}
				wb, err := ReadBytes(saved)
				must(t, err)
				if wb.Sheets[0].At(9, 4).Num != 77 {
					t.Error("edit lost")
				}
				bad := patchZip(t, saved, rel, func(x string) string {
					return strings.Replace(x, "</Relationships>", `<Relationship Id="new" Type="`+docRelNS+`/image" Target="../absent.png"/></Relationships>`, 1)
				})
				if _, _, err = Guard(b, bad); err == nil || !strings.Contains(err.Error(), "absent.png") {
					t.Errorf("new damage: %v", err)
				}
			}
		})
	}
}

func TestInheritedMissingIDDoesNotMaskDamage(t *testing.T) {
	src, err := os.ReadFile("testdata/kinds_xlsxwriter.xlsx")
	must(t, err)
	const part = "xl/theme/theme1.xml"
	add := func(b []byte, x string) []byte {
		return patchZip(t, b, part, func(s string) string { return strings.Replace(s, "</a:theme>", x+"</a:theme>", 1) })
	}
	before := add(src, `<x xmlns:r="`+docRelNS+`" r:id="missing"/>`)
	for _, x := range []string{`<x xmlns:r="` + docRelNS + `" r:id="another"/>`, `<bad:tag/>`} {
		if err := verifyChange(before, add(before, x), nil); err == nil {
			t.Errorf("missed %s", x)
		}
	}
}

// A matching length, address or ordinal is not evidence that the text
// survived. A second defect in a part must also be checked independently.
func TestInheritedLimitsCompareContent(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	for _, c := range []string{"A1", "A2"} {
		tip := "tip" + c
		must(t, f.SetCellStr("Sheet1", c, "label"+c))
		must(t, f.SetCellHyperLink("Sheet1", c, "https://example.org/"+c, "External", excelize.HyperlinkOpts{Tooltip: &tip}))
		must(t, f.AddComment("Sheet1", excelize.Comment{Cell: c, Text: "note" + c, Author: "writer"}))
	}
	buf, err := f.WriteToBuffer()
	must(t, err)
	for _, tc := range []struct {
		part, prefix string
		n            int
	}{
		{"xl/worksheets/_rels/sheet1.xml.rels", "https://example.org/", 2100},
		{"xl/worksheets/sheet1.xml", "tip", 300},
		{"xl/comments1.xml", "note", 33000},
		{"xl/sharedStrings.xml", "label", 33000},
	} {
		t.Run(tc.prefix, func(t *testing.T) {
			replace := func(data []byte, from, to string) []byte {
				return patchZip(t, data, tc.part, func(s string) string {
					if !strings.Contains(s, from) {
						t.Fatalf("missing %.40s", from)
					}
					return strings.Replace(s, from, to, 1)
				})
			}
			text := strings.Repeat("x", tc.n)
			other := strings.Repeat("y", tc.n)
			before := replace(buf.Bytes(), tc.prefix+"A1", text)
			if verifySave(before) == nil {
				t.Fatal("fixture did not exceed the limit")
			}
			if tc.prefix == "tip" {
				// A different XML spelling of the same attribute.
				escaped := replace(before, `tooltip="`+text, `tooltip = "`+strings.Repeat("&#120;", tc.n))
				must(t, verifyChange(escaped, before, nil))
			}
			for _, from := range []string{text, tc.prefix + "A2"} {
				if err := verifyChange(before, replace(before, from, other), nil); err == nil {
					t.Errorf("allowed different text replacing %.20s", from)
				}
			}
			must(t, verifyChange(before, replace(before, tc.prefix+"A2", text), nil))
		})
	}
}

func TestInheritedRelationshipIsLocal(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	_, err := f.NewSheet("Other")
	must(t, err)
	buf, err := f.WriteToBuffer()
	must(t, err)
	add := func(data []byte, part, tag string) []byte {
		return patchZip(t, data, "xl/worksheets/"+part+".xml", func(s string) string {
			return strings.Replace(s, "</worksheet>", `<`+tag+` xmlns:r="`+docRelNS+`" r:id="rId17"/></worksheet>`, 1)
		})
	}
	before := add(buf.Bytes(), "sheet1", "picture")
	for _, after := range [][]byte{add(before, "sheet1", "drawing"), add(before, "sheet2", "picture")} {
		if err := verifyChange(before, after, nil); err == nil || !strings.Contains(err.Error(), "rId17") {
			t.Errorf("new unresolved reference: %v", err)
		}
	}
}
