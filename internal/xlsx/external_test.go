package xlsx

import (
	"archive/zip"
	"bytes"
	"fmt"
	"html"
	"os"
	"path/filepath"
	"sort"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// linkedParts is a workbook as Excel saves one with links: sheet S holds
// cells ("B1": "=formula|stored result" or a number), and the values kept of
// the workbook [1] are A1:A3 = 7, 3, "apple" and a blank A4 of its Rates.
// The workbook has a sheet Rates and a table Sales of its own, which are not
// the other's; [2] is a DDE link. calc is the calcPr element's attributes.
func linkedParts(t *testing.T, cells map[string]string, calc string) []byte {
	t.Helper()
	const (
		ns   = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
		rel  = `http://schemas.openxmlformats.org/officeDocument/2006/relationships/`
		pkgR = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
		ct   = `application/vnd.openxmlformats-officedocument.spreadsheetml.`
	)
	rows := map[int][]string{}
	for ref := range cells {
		r, _, _ := grid.ParseCell(ref)
		rows[r] = append(rows[r], ref)
	}
	var sheet strings.Builder
	for r := 1; r <= 40; r++ {
		if len(rows[r]) == 0 {
			continue
		}
		sort.Strings(rows[r])
		fmt.Fprintf(&sheet, `<row r="%d">`, r)
		for _, ref := range rows[r] {
			v := cells[ref]
			if !strings.HasPrefix(v, "=") {
				fmt.Fprintf(&sheet, `<c r="%s"><v>%s</v></c>`, ref, v)
				continue
			}
			f, stored, ok := strings.Cut(v[1:], "|")
			typ := ""
			if strings.HasPrefix(stored, "#") {
				typ = ` t="e"`
			}
			if ok {
				stored = "<v>" + stored + "</v>"
			}
			fmt.Fprintf(&sheet, `<c r="%s"%s><f>%s</f>%s</c>`, ref, typ, html.EscapeString(f), stored)
		}
		sheet.WriteString(`</row>`)
	}
	parts := [][2]string{
		{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
			`<Override PartName="/xl/workbook.xml" ContentType="` + ct + `sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="` + ct + `worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="` + ct + `worksheet+xml"/>` +
			`<Override PartName="/xl/tables/table1.xml" ContentType="` + ct + `table+xml"/>` +
			`<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="` + ct + `externalLink+xml"/><Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="` + ct + `externalLink+xml"/></Types>`},
		{"_rels/.rels", pkgR + `<Relationship Id="rId1" Type="` + rel + `officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook ` + ns + `><sheets><sheet name="S" sheetId="1" r:id="rId1"/><sheet name="Rates" sheetId="2" r:id="rId2"/></sheets>` +
			`<externalReferences><externalReference r:id="rId4"/><externalReference r:id="rId3"/></externalReferences>` +
			`<definedNames><definedName name="Euro">[1]Rates!$A$2</definedName></definedNames><calcPr calcId="191029"` + calc + `/></workbook>`},
		// The links are numbered by the workbook's list, not by their files.
		{"xl/_rels/workbook.xml.rels", pkgR + `<Relationship Id="rId1" Type="` + rel + `worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="` + rel + `worksheet" Target="worksheets/sheet2.xml"/>` +
			`<Relationship Id="rId3" Type="` + rel + `externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId4" Type="` + rel + `externalLink" Target="externalLinks/externalLink2.xml"/></Relationships>`},
		{"xl/worksheets/sheet1.xml", `<worksheet ` + ns + `><sheetData>` + sheet.String() + `</sheetData></worksheet>`},
		{"xl/worksheets/sheet2.xml", `<worksheet ` + ns + `><sheetData><row r="1"><c r="A1"><v>1000</v></c><c r="C1" t="inlineStr"><is><t>Units</t></is></c></row><row r="2"><c r="A2"><v>2000</v></c><c r="C2"><v>5</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`},
		{"xl/worksheets/_rels/sheet2.xml.rels", pkgR + `<Relationship Id="rId1" Type="` + rel + `table" Target="../tables/table1.xml"/></Relationships>`},
		{"xl/tables/table1.xml", `<table ` + ns + ` id="1" name="Sales" displayName="Sales" ref="C1:C2"><autoFilter ref="C1:C2"/><tableColumns count="1"><tableColumn id="1" name="Units"/></tableColumns></table>`},
		{"xl/externalLinks/externalLink1.xml", `<externalLink ` + ns + `><ddeLink ddeService="x" ddeTopic="y"/></externalLink>`},
		{"xl/externalLinks/externalLink2.xml", `<externalLink ` + ns + `><externalBook r:id="rId1"><sheetNames><sheetName val="Cover"/><sheetName val="Rates"/></sheetNames>` +
			`<sheetDataSet><sheetData sheetId="0"/><sheetData sheetId="1" refreshError="1"><row r="1"><cell r="A1"><v>7</v></cell></row><row r="1"><cell r="B1" t="e"><v>#N/A</v></cell></row>` +
			`<row r="2"><cell r="A2"><v>3</v></cell><cell r="B2" t="b"><v>1</v></cell></row><row r="3"><cell r="A3" t="str"><v>apple</v></cell></row><row r="4"><cell r="A4"/></row></sheetData></sheetDataSet></externalBook></externalLink>`},
		{"xl/externalLinks/_rels/externalLink2.xml.rels", pkgR + `<Relationship Id="rId1" Type="` + rel + `externalLinkPath" Target="Other.xlsx" TargetMode="External"/></Relationships>`},
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, p := range parts {
		w, _ := zw.Create(p[0])
		w.Write([]byte(p[1]))
	}
	must(t, zw.Close())
	return out.Bytes()
}

// linkedCells are the formulas of the tests below. The kept A1 is 7, A2 is 3.
var linkedCells = map[string]string{
	"A1": "2", "A2": "5",
	"B1":  "=[1]Rates!A1*A1|14",                              // agrees with the kept value
	"B2":  "=[1]Rates!A2*A1|100",                             // does not
	"B3":  "=[1]Rates!A1+1",                                  // no result
	"B4":  "=B2+1|101",                                       // reads one that differs
	"B5":  "=B2+2",                                           // and without a result
	"B6":  "=SUM([1]!Sales[Units])*A1|42",                    // a table of the closed workbook
	"B7":  "=SUM([1]!Sales[Units])",                          // no result
	"B8":  "=B6+A2",                                          // reads the stored one
	"B9":  "=[1]Rates!B9",                                    // nothing is kept
	"B10": "=COUNTIF([1]Rates!A1:A2,7)|1",                    // what Excel does with the workbook open only
	"B11": "=A2+1|6",                                         //
	"B12": "=SUM([1]!Sales[Units])+TODAY()*0|42",             // volatile
	"B13": "=Euro*A1|100",                                    // through a name
	"B14": "=SUM(Rates!A1:A2,Sales[Units])+[1]Rates!A1|3012", // this workbook's own beside it
	"B15": "=[2]Rates!A1|9",                                  // a DDE link
	"B16": "=[1]Rates!A3&IF([1]Rates!A4=0,\"-\",\"+\")&B1",   // text, a blank
	"B18": "=SUM([1]!Sales[Units])+SUM(Sales[Units])|47",
	"B17": "=VLOOKUP(7,[1]Rates!A:B,1,FALSE)+SUM([1]Rates!A1:A2)", //
}

// resultsOf lists a sheet's results as saved: "?" where there is none.
func resultsOf(t *testing.T, data []byte) map[string]string {
	t.Helper()
	wb, err := ReadBytes(data)
	must(t, err)
	out := map[string]string{}
	s := wb.Sheet("S")
	s.Each(s.Used(), func(r, c int, cell *grid.Cell) {
		if cell.Formula == "" {
			return
		}
		out[grid.CellName(r, c)] = "?"
		if !cell.Pending {
			out[grid.CellName(r, c)] = show(valueOnly(*cell))
		}
	})
	return out
}

func wantResults(t *testing.T, got map[string]string, want string) {
	t.Helper()
	for _, w := range strings.Fields(want) {
		cell, v, _ := strings.Cut(w, "=")
		if got[cell] != v {
			t.Errorf("%s: %s, want %s", cell, got[cell], v)
		}
	}
}

// What Excel stored stays, whether the kept values give it or not, and
// what reads it goes on from it; only a missing result is worked out.
const linkedFixed = `B1=14 B2=100 B3=8 B4=101 B5=102 B6=42 B7=#REF! B8=47 B9=? B10=1 B11=6 B12=42 B13=100 B14=3012 B15=9 B16="apple-14" B17=17 B18=47`

func TestCheckLinks(t *testing.T) {
	data := linkedParts(t, linkedCells, "")
	bothEditors(t, func(t *testing.T) {
		res := checkData(t, "l.xlsx", data)
		if len(res.Differ) > 0 {
			t.Errorf("called wrong: %+v", res.Differ)
		}
		if len(res.Changes) != 6 || len(res.Unknown) != 1 || !strings.Contains(res.Unknown[0].Why, "another workbook") {
			t.Errorf("changes %+v, unknown %+v", res.Changes, res.Unknown)
		}
		wantResults(t, resultsOf(t, res.Data), linkedFixed)
		fixedTwice(t, data, res)
	})
	// Reading computes the missing ones alike.
	wb, err := ReadBytes(data)
	must(t, err)
	for cell, want := range map[string]string{"B3": "8", "B7": "#REF!", "B8": "47", "B5": "102"} {
		r, c, _ := grid.ParseCell(cell)
		if v := wb.Value(wb.Sheet("S"), r, c); v.Pending || show(valueOnly(*v)) != want {
			t.Errorf("read %s: %+v, want %s", cell, v, want)
		}
	}
}

func TestEditLinks(t *testing.T) {
	data := linkedParts(t, linkedCells, "")
	type editor interface {
		Set(string, int, int, input.Value) error
		InsertRows(string, int, int) error
		DeleteRows(string, int, int) error
		Warnings() []string
		Save(bool) error
	}
	for _, tt := range []struct {
		name string
		edit func(editor) error
		want string
		warn string // a warning says so; "" for none about other workbooks
	}{
		{"unrelated", func(e editor) error { return e.Set("S", 30, 1, input.Parse("1", false)) }, linkedFixed, ""},
		// The other workbook's Rates and Sales are not this one's.
		{"same sheet name", func(e editor) error { return e.Set("Rates", 1, 1, input.Parse("1", false)) },
			strings.Replace(linkedFixed, "B14=3012", "B14=2013", 1), "B14"},
		{"rows elsewhere", func(e editor) error { return e.InsertRows("Rates", 9, 2) }, linkedFixed, ""},
		{"rows below", func(e editor) error { return e.InsertRows("S", 25, 1) }, linkedFixed, ""},
		{"rows above", func(e editor) error { return e.InsertRows("S", 1, 1) },
			`B2=14 B3=100 B4=8 B5=101 B6=102 B7=42 B8=#REF! B9=47 B10=? B11=1 B12=6 B13=42 B14=100 B15=3012 B16=9 B19=47`, ""},
		{"what a reader reads", func(e editor) error { return e.Set("S", 2, 1, input.Parse("6", false)) },
			strings.NewReplacer("B8=47", "B8=48", "B11=6", "B11=7").Replace(linkedFixed), ""},
		// Excel recalculates what reads A1: from the kept values, and #REF!
		// for the table.
		{"what they read", func(e editor) error { return e.Set("S", 1, 1, input.Parse("3", false)) },
			`B1=21 B2=9 B3=8 B4=10 B5=11 B6=#REF! B7=#REF! B8=#REF! B9=? B10=1 B11=6 B12=42 B13=9 B14=3012 B15=9 B16="apple-21" B17=17`, "B1, S!B2, S!B6, S!B13"},
		{"the formulas", func(e editor) error {
			for at, f := range map[int]string{2: "=[1]Rates!A2", 6: "=SUM([1]!Sales[Units])", 10: "=COUNTIF([1]Rates!A1:A2,3)", 15: "=[2]Rates!A2"} {
				if err := e.Set("S", at, 2, input.Parse(f, false)); err != nil {
					return err
				}
			}
			return nil
		}, `B2=3 B4=4 B5=5 B6=#REF! B8=#REF! B10=? B15=? B1=14 B12=42`, "B2, S!B6"},
	} {
		for _, mode := range []string{"always", "never"} {
			t.Run(tt.name+"/"+mode, func(t *testing.T) {
				t.Setenv("SHEETS_STREAM", mode)
				path := filepath.Join(t.TempDir(), "l.xlsx")
				must(t, os.WriteFile(path, data, 0o644))
				var e editor
				var err error
				if mode == "never" {
					e, err = OpenEditorData(path, data)
				} else {
					e, err = OpenAuto(path, data)
				}
				must(t, err)
				must(t, tt.edit(e))
				must(t, e.Save(false))
				saved, err := os.ReadFile(path)
				must(t, err)
				wantResults(t, resultsOf(t, saved), tt.want)
				var about []string
				for _, w := range e.Warnings() {
					if strings.Contains(w, "another workbook") {
						about = append(about, w)
					}
				}
				if all := strings.Join(about, "\n"); (all == "") != (tt.warn == "") || !strings.Contains(all, tt.warn) {
					t.Errorf("warnings: %q, want about %q", about, tt.warn)
				}
				// What was saved is vouched for, and stays as it is.
				res := checkData(t, "l.xlsx", saved)
				if res.Data != nil || len(res.Differ) > 0 {
					t.Errorf("then check --fix changes %+v, and calls wrong %+v", res.Changes, res.Differ)
				}
			})
		}
	}
}

// Results the file marks as out of date: those the kept values give are
// brought up to date; a table's is not replaced by #REF!, but not vouched
// for either.
func TestStaleLinks(t *testing.T) {
	data := linkedParts(t, linkedCells, ` fullCalcOnLoad="1"`)
	bothEditors(t, func(t *testing.T) {
		res := checkData(t, "l.xlsx", data)
		wantResults(t, resultsOf(t, res.Data), `B1=14 B2=6 B3=8 B4=7 B5=8 B6=? B7=#REF! B8=? B9=? B10=? B11=6 B12=? B13=6 B14=3012 B15=? B16="apple-14" B17=17`)
		if c, ok := changesOf(res)["dropped B6"]; !ok || !strings.Contains(c.Why, "another workbook") {
			t.Errorf("B6: %+v", c)
		}
	})
}

// Table columns in arithmetic: in an array formula they stand for their
// cells, whichever way the file marks it; in a plain one stored so, sheets
// does not say.
func TestArrayOverTable(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "2",
		"B1": "=SUM(IF(Sales[Units]=5,Sales[Units]*A1,0))|10",
		"B2": "=SUM(IF(Sales[Units]=5,Sales[Units]*A1,1))",
		"B3": "=SUM(IF(Sales[Units]=5,Sales[Units]*A1,2))"}, "")
	data = patchZip(t, data, "xl/worksheets/sheet1.xml", func(x string) string {
		return strings.NewReplacer(`<c r="B1"><f>`, `<c r="B1"><f t="array" ref="B1">`, `<c r="B2"><f>`, `<c r="B2"><f t="array" ref="B2">`).Replace(x)
	})
	// Two rows of data, not one.
	data = patchZip(t, data, "xl/worksheets/sheet2.xml", func(x string) string {
		return strings.Replace(x, `</row></sheetData>`, `</row><row r="3"><c r="C3"><v>5</v></c></row></sheetData>`, 1)
	})
	data = patchZip(t, data, "xl/tables/table1.xml", func(x string) string { return strings.ReplaceAll(x, "C1:C2", "C1:C3") })
	bothEditors(t, func(t *testing.T) {
		res := checkData(t, "a.xlsx", data)
		if res.Compared != 1 || len(res.Differ) != 1 { // B1 stores 10: it is 20
			t.Errorf("compared %d, differ %+v", res.Compared, res.Differ)
		}
		wantResults(t, resultsOf(t, res.Data), "B1=10 B2=20 B3=?")
		fixedTwice(t, data, res)
		path := filepath.Join(t.TempDir(), "a.xlsx")
		must(t, os.WriteFile(path, data, 0o644))
		var e interface {
			Set(string, int, int, input.Value) error
			InsertRows(string, int, int) error
			Save(bool) error
		}
		var err error
		if os.Getenv("SHEETS_STREAM") == "never" {
			e, err = OpenEditorData(path, data)
		} else {
			e, err = OpenAuto(path, data)
		}
		must(t, err)
		must(t, e.InsertRows("Rates", 1, 2))
		must(t, e.InsertRows("S", 2, 1))
		must(t, e.Set("Rates", 4, 3, input.Parse("6", false)))
		must(t, e.Save(false))
		saved, err := os.ReadFile(path)
		must(t, err)
		wantResults(t, resultsOf(t, saved), "B1=10 B3=11 B4=?")
	})
}
