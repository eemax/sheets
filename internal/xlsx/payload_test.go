package xlsx

import (
	"encoding/xml"
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

// One row with both kinds of rich strings, including properties not
// expressible by SetCellRichText. Two links share a relationship but
// have different locations. The second is outside the range being moved.
func payloadBook(t *testing.T) []byte {
	t.Helper()
	data := made(t, false, func(f *excelize.File) {
		_, err := f.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
		must(t, err)
		must(t, f.SetCellStr("Src", "B1", "shared"))
		must(t, f.SetCellHyperLink("Src", "B1", "plan.xlsx", "External"))
		must(t, f.AddComment("Src", excelize.Comment{Cell: "D1", Author: "Editor", Text: "keep"}))
	})
	p, err := openParts(data)
	must(t, err)
	p.put(metadataPart, []byte(`<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="2"><metadataType name="XLRICHVALUE" copy="1" pasteAll="1" pasteValues="1"/><metadataType name="CUSTOM" cellMeta="1" copy="1" pasteAll="1"/></metadataTypes><cellMetadata count="1"><bk><rc t="2" v="0"/></bk></cellMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>`))
	p.addRel(p.wbPath, metadataType, "metadata.xml")
	p.typed(metadataPart, metadataCT)
	p.put("xl/sharedStrings.xml", []byte(`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><r><t xml:space="preserve">red </t></r><r><rPr><b/><color theme="4" tint="0.25"/><vertAlign val="superscript"/></rPr><t>oak</t></r><rPh sb="0" eb="3"><t>guide</t></rPh><phoneticPr fontId="0" type="Hiragana"/></si></sst>`))
	b, err := readPart(data, "Src")
	must(t, err)
	s := string(b)
	s = s[:strings.Index(s, "<sheetData>")] + `<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1" t="s" ph="1"><v>0</v></c><c r="C1" t="inlineStr"><is><r><t>leaf</t></r><r><rPr><i/><u val="double"/></rPr><t xml:space="preserve"> &amp; bark</t></r></is></c><c r="D1" t="inlineStr" s="1"><is><t>plain</t></is></c><c r="E1" t="e" vm="1"><v>#VALUE!</v></c><c r="F1"><f ca="1">2+3</f><v>5</v></c><c r="G1" t="inlineStr"><is><t>outside</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row></sheetData>` + s[strings.Index(s, "</sheetData>")+len("</sheetData>"):]
	s = s[:strings.Index(s, "<hyperlinks>")] +
		`<conditionalFormatting sqref="C1"><cfRule type="expression" priority="1"><formula>TRUE()</formula></cfRule></conditionalFormatting>` +
		`<dataValidations count="1"><dataValidation sqref="D1" type="textLength" operator="lessThan"><formula1>20</formula1></dataValidation></dataValidations>` +
		`<hyperlinks><hyperlink ref="B1" r:id="rId1" location="Plan!B7" tooltip="open &amp; view" display="summary"/><hyperlink ref="D1" location="Src!A1" tooltip="here"/><hyperlink ref="G1" r:id="rId1" location="Plan!C9"/></hyperlinks>` + s[strings.Index(s, "</hyperlinks>")+len("</hyperlinks>"):]
	p.put(p.sheets["Src"], []byte(s))
	data, err = p.file()
	must(t, err)
	return data
}

type payloadEditor interface {
	bothEditor
	Fill(string, grid.Range, FillOptions) (FillResult, error)
	Replace(string, *grid.Range, func(string) (string, bool), bool) ([]Replacement, []string, error)
	Close() error
}

// Inspect the stored cells and the actual runs, not just the concatenated
// text a reader would return for both rich and plain strings.
func TestCellPayloads(t *testing.T) {
	data := payloadBook(t)
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, op := range []string{"copy", "move", "sort", "fill", "replace", "sheet copy", "values", "overlap", "streamable sort"} {
			t.Run(op, func(t *testing.T) {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				src := data
				if op == "streamable sort" {
					src = patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
						return s[:strings.Index(s, "<hyperlinks>")] + s[strings.Index(s, "</hyperlinks>")+len("</hyperlinks>"):]
					})
				}
				must(t, os.WriteFile(file, src, 0600))
				e := open(file).(payloadEditor)
				defer e.Close()
				sheet, row, col := "Src", 1, 1
				r := rng("A1:F1")
				var err error
				switch op {
				case "copy", "values":
					sheet, row, col = "Rates", 3, 2
					_, err = e.CopyRange("Src", r, sheet, rng("B3"), CopyOptions{Values: op == "values"})
				case "move":
					sheet, row, col = "Rates", 3, 2
					_, err = e.MoveRange("Src", r, sheet, rng("B3"))
				case "overlap":
					col = 2
					_, err = e.MoveRange("Src", rng("A1:E1"), sheet, rng("B1"))
				case "sort", "streamable sort":
					row = 2
					area := rng("A1:F2")
					if op == "streamable sort" {
						area = rng("A1:C2")
					}
					_, err = e.SortRange(sheet, area, []SortKey{{Col: 1}})
					if a, ok := e.(*Auto); ok && op == "streamable sort" && !a.Streaming() {
						t.Fatal("did not stream")
					}
				case "fill":
					row = 3
					_, err = e.Fill(sheet, r, FillOptions{Count: 3})
				case "replace":
					_, _, err = e.Replace(sheet, nil, func(s string) (string, bool) {
						if s == "=2+3" {
							return "=3+2", true
						}
						return "now", s == "plain"
					}, true)
				case "sheet copy":
					sheet = "Next"
					_, err = e.CopySheet("Src", sheet)
				}
				must(t, err)
				must(t, e.Save(false))
				got, err := os.ReadFile(file)
				must(t, err)
				b, err := readPart(got, sheet)
				must(t, err)
				var ws struct {
					Rules []struct {
						At string `xml:"sqref,attr"`
					} `xml:"conditionalFormatting"`
					Validations []struct {
						At string `xml:"sqref,attr"`
					} `xml:"dataValidations>dataValidation"`
					Cells []struct {
						Ref   string `xml:"r,attr"`
						Style int    `xml:"s,attr"`
						Ph    bool   `xml:"ph,attr"`
						Vm    int    `xml:"vm,attr"`
						Type  string `xml:"t,attr"`
						V     string `xml:"v"`
						Body  string `xml:",innerxml"`
					} `xml:"sheetData>row>c"`
				}
				must(t, xml.Unmarshal(b, &ws))
				at := func(i int) string { return grid.CellName(row, col+i) }
				// A sort carries the cell but not the range rules.
				ruleRow := row
				if op == "sort" || op == "streamable sort" {
					ruleRow = 1
				}
				for i, areas := range map[int][]struct {
					At string `xml:"sqref,attr"`
				}{2: ws.Rules, 3: ws.Validations} {
					has := false
					for _, area := range areas {
						for _, ref := range strings.Fields(area.At) {
							if r, err := grid.ParseRange(ref); err == nil && r.Contains(ruleRow, col+i) {
								has = true
							}
						}
					}
					if has != (op != "values") {
						t.Errorf("rules at %s: %v", grid.CellName(ruleRow, col+i), areas)
					}
				}
				var found [6]bool
				for _, c := range ws.Cells {
					switch c.Ref {
					case at(1):
						found[1] = c.Type == "s" && c.V == "0" && c.Ph
					case at(2):
						found[2] = c.Type == "inlineStr" && strings.Count(c.Body, "<r>") == 2 && strings.Contains(c.Body, `<rPr><i`) && strings.Contains(c.Body, `<u val="double"`)
					case at(3):
						found[3] = c.Style == 1 || op == "values"
					case at(4):
						found[4] = c.Type == "e" && c.Vm == 1 && c.V == "#VALUE!"
					case at(5):
						text := "2+3"
						if op == "replace" {
							text = "3+2"
						}
						found[5] = c.V == "5" && (op == "values" && !strings.Contains(c.Body, "<f") || strings.Contains(c.Body, text) && strings.Contains(c.Body, " ca="))
					}
				}
				for i := 1; i <= 5; i++ {
					if !found[i] && !(i >= 3 && op == "streamable sort" || i == 5 && op == "overlap") {
						t.Errorf("%s did not keep its payload: %s", at(i), b)
					}
				}
				sst := partOf(t, got, "xl/sharedStrings.xml")
				for _, x := range []string{`<b`, `theme="4"`, `tint="0.25"`, `val="superscript"`, `<rPh`, `guide`, `type="Hiragana"`, `xml:space="preserve"`} {
					if !strings.Contains(sst, x) {
						t.Errorf("lost %s in %s", x, sst)
					}
				}
				wb, err := ReadBytes(got)
				must(t, err)
				expect(t, wb, sheet, map[string]string{at(1): "red oak", at(2): "leaf & bark"})
				if op == "streamable sort" {
					return
				}
				s := wb.Sheet(sheet)
				plain := "plain"
				if op == "replace" {
					plain = "now"
				}
				expect(t, wb, sheet, map[string]string{at(3): plain})
				link := func(sh string, where string) grid.Link {
					for _, l := range wb.Sheet(sh).Links {
						if grid.CellName(l.Row, l.Col) == where {
							return l
						}
					}
					return grid.Link{}
				}
				if l := link("Src", "G1"); l.URL != "plan.xlsx" || l.Location != "Plan!C9" {
					t.Errorf("other link changed: %+v", l)
				}
				if op == "values" {
					if len(s.Links)+len(s.Notes) != 0 {
						t.Errorf("values brought a link or note")
					}
					return
				}
				if l := link(sheet, at(1)); l.URL != "plan.xlsx" || l.Location != "Plan!B7" || l.Tooltip != "open & view" || l.Display != "summary" {
					t.Errorf("external link: %+v", l)
				}
				if l := link(sheet, at(3)); l.Location != "Src!A1" || l.Tooltip != "here" {
					t.Errorf("local link: %+v", l)
				}
				has := false
				for _, n := range s.Notes {
					if n.Row == row && n.Col == col+3 && n.Text == "keep" {
						has = true
					}
				}
				if has != (op != "fill") {
					t.Errorf("notes: %+v", s.Notes)
				}
				if op == "move" || op == "sort" {
					expect(t, wb, "Src", map[string]string{"B1": "", "C1": "", "E1": ""})
					if l := link("Src", "B1"); l.URL != "" {
						t.Errorf("old link: %+v", l)
					}
				}
			})
		}
		t.Run("cell metadata", func(t *testing.T) {
			file := filepath.Join(t.TempDir(), "book.xlsx")
			src := patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string { return strings.Replace(s, `<c r="A1">`, `<c r="A1" cm="1">`, 1) })
			must(t, os.WriteFile(file, src, 0600))
			e := open(file).(payloadEditor)
			defer e.Close()
			_, err := e.MoveRange("Src", rng("A1"), "Rates", rng("B3"))
			must(t, err)
			must(t, e.Save(false))
			got, err := os.ReadFile(file)
			must(t, err)
			for _, sheet := range []string{"Src", "Rates"} {
				b, err := readPart(got, sheet)
				must(t, err)
				if strings.Contains(string(b), ` cm="1"`) != (sheet == "Rates") {
					t.Errorf("cell metadata: %s", b)
				}
			}
		})
		for _, what := range []string{"shared", "inline", "series", "metadata", "range link"} {
			t.Run("refuse "+what, func(t *testing.T) {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				must(t, os.WriteFile(file, data, 0600))
				if what == "series" || what == "range link" {
					rewritePart(t, file, "xl/worksheets/sheet1.xml", func(s string) string {
						if what == "series" {
							return strings.Replace(s, "bark", "bark 1", 1)
						}
						return strings.Replace(s, `hyperlink ref="B1"`, `hyperlink ref="B1:C1"`, 1)
					})
				}
				e := open(file).(payloadEditor)
				defer e.Close()
				var err error
				switch what {
				case "series":
					_, err = e.Fill("Src", rng("C1"), FillOptions{Count: 3})
				case "range link":
					_, err = e.MoveRange("Src", rng("C1"), "Rates", rng("B2"))
				default:
					r := rng(map[string]string{"shared": "B1", "inline": "C1", "metadata": "E1"}[what])
					_, _, err = e.Replace("Src", &r, func(string) (string, bool) { return "new", true }, false)
				}
				if err == nil || !strings.Contains(err.Error(), "Excel") {
					t.Errorf("wanted refusal and guidance, got %v", err)
				}
			})
		}
	})
	// Neither inline runs nor a phonetic flag here: a held workbook
	// must also know when the only run is in the shared strings table.
	t.Run("held", func(t *testing.T) {
		src := patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
			return s[:strings.Index(s, "<sheetData>")] + `<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>` + s[strings.Index(s, "</sheetData>")+len("</sheetData>"):]
		})
		file := filepath.Join(t.TempDir(), "book.xlsx")
		st := NewState(src)
		st.Warm()
		held := Hold(file, st)
		defer held.End()
		held.Thinly(nil)
		e, err := OpenState(file, st)
		must(t, err)
		defer e.Close()
		_, err = e.MoveRange("Src", rng("A1"), "Rates", rng("C3"))
		must(t, err)
		must(t, e.Save(false))
		b, err := readPart(held.Data(), "Rates")
		must(t, err)
		if !strings.Contains(string(b), `<c r="C3" t="s"><v>0</v>`) {
			t.Errorf("lost runs: %s", b)
		}
	})
	t.Run("sheet from another workbook", func(t *testing.T) {
		into := made(t, false, func(*excelize.File) {})
		got, _, notes, err := brought(t, into, Other{Name: "other.xlsx", Data: data}, "Src", "New")
		must(t, err)
		sst := partOf(t, got, "xl/sharedStrings.xml")
		if !strings.Contains(sst, `type="Hiragana"`) || !strings.Contains(sst, `val="superscript"`) {
			t.Errorf("shared runs: %s", sst)
		}
		b, err := readPart(got, "New")
		must(t, err)
		for _, part := range []string{` ph=`, `val="double"`, `location="Plan!B7"`, `location="New!A1"`} {
			if !strings.Contains(string(b), part) {
				t.Errorf("missing %s: %s", part, b)
			}
		}
		if !strings.Contains(strings.Join(notes, " "), "linked data type") {
			t.Errorf("no notice of value metadata left behind: %v", notes)
		}
	})
	ext := patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
		return strings.Replace(s, "</c>", `<extLst><ext uri="test"><extra xmlns="urn:extra"><c><v>unrelated</v></c></extra></ext></extLst></c>`, 1)
	})
	for _, full := range []bool{true, false} {
		t.Run(fmt.Sprintf("extension/full=%v", full), func(t *testing.T) {
			var err error
			if full {
				_, err = OpenEditorData("book.xlsx", ext)
			} else {
				a, x := OpenAuto("book.xlsx", ext)
				must(t, x)
				defer a.Close()
				_, err = a.CopySheet("Src", "Next")
			}
			if err == nil || !strings.Contains(err.Error(), "A1 has a cell extension") {
				t.Errorf("extension: %v", err)
			}
		})
	}
}

// phoneticPr says how guides would look. Only rPh actually ties one
// to a span of the text. Both can occur without any rich text runs.
func TestPhoneticSettings(t *testing.T) {
	data := made(t, false, func(f *excelize.File) {
		must(t, f.SetCellStr("Src", "A1", "紙 1"))
	})
	const settings = `<phoneticPr fontId="0" type="noConversion"/>`
	data = patchZip(t, data, "xl/sharedStrings.xml", func(s string) string {
		return strings.Replace(s, "</si>", settings+"</si>", 1)
	})
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
		return strings.Replace(s, "</row>", `<c r="B1" t="inlineStr" ph="1"><is><t>本 1</t>`+settings+`</is></c></row>`, 1)
	})
	inEditors(t, func(t *testing.T, open func(string) bothEditor) {
		for _, op := range []string{"replace", "fill", "copy", "shared guide", "inline guide"} {
			t.Run(op, func(t *testing.T) {
				file := filepath.Join(t.TempDir(), "book.xlsx")
				must(t, os.WriteFile(file, data, 0600))
				if strings.HasSuffix(op, "guide") {
					part := "xl/sharedStrings.xml"
					if op == "inline guide" {
						part = "xl/worksheets/sheet1.xml"
					}
					rewritePart(t, file, part, func(s string) string {
						return strings.Replace(s, settings, `<rPh sb="0" eb="1"><t>guide</t></rPh>`+settings, 1)
					})
				}
				e := open(file).(payloadEditor)
				defer e.Close()
				r := rng("A1:B1")
				want := map[string]string{"A1": "紙 1", "B1": "本 1"}
				var err error
				switch op {
				case "replace":
					_, _, err = e.Replace("Src", &r, func(s string) (string, bool) { return s + "a", true }, false)
					want["A1"], want["B1"] = "紙 1a", "本 1a"
				case "copy":
					_, err = e.CopyRange("Src", r, "Src", rng("A2"), CopyOptions{})
					want["A2"], want["B2"] = want["A1"], want["B1"]
				default:
					_, err = e.Fill("Src", r, FillOptions{Count: 2})
					want["A2"], want["B2"] = "紙 2", "本 2"
				}
				if strings.HasSuffix(op, "guide") {
					if err == nil || !strings.Contains(err.Error(), "phonetic guides") {
						t.Fatalf("wanted refusal for guide, got %v", err)
					}
					return
				}
				must(t, err)
				must(t, e.Save(false))
				got, err := os.ReadFile(file)
				must(t, err)
				wb, err := ReadBytes(got)
				must(t, err)
				expect(t, wb, "Src", want)
				if op == "copy" {
					b, err := readPart(got, "Src")
					must(t, err)
					if strings.Count(string(b), "<phoneticPr") != 2 || !strings.Contains(string(b), `<c r="A2" t="s"><v>0</v>`) {
						t.Errorf("lost phonetic settings on copy: %s", b)
					}
				}
			})
		}
	})
}
