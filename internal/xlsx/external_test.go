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
			} else if strings.HasPrefix(stored, `"`) {
				typ, stored = ` t="str"`, strings.Trim(stored, `"`)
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

// Results the file marks as out of date. Where another workbook is why sheets
// cannot tell what one should be, it stays in the file and is not vouched
// for, however many fixes and edits elsewhere follow.
func TestStaleLinks(t *testing.T) {
	data := linkedParts(t, linkedCells, ` fullCalcOnLoad="1"`)
	const known = `B1=14 B2=? B3=8 B4=? B5=? B6=? B7=#REF! B8=? B9=? B10=? B11=6 B12=? B13=? B14=3012 B15=? B16="apple-14" B17=17 B18=?`
	kept := map[string]float64{"B2": 100, "B4": 101, "B6": 42, "B10": 1, "B12": 42, "B13": 100, "B15": 9, "B18": 47}
	still := func(t *testing.T, step string, data []byte) {
		t.Helper()
		t.Run(step, func(t *testing.T) {
			wantResults(t, resultsOf(t, data), known)
			wb, err := ReadBytes(data)
			must(t, err)
			for ref, want := range kept {
				r, c, _ := grid.ParseCell(ref)
				if v := wb.Sheet("S").Get(r, c); !v.Pending || v.Kind != grid.Number || v.Num != want {
					t.Errorf("%s holds %+v, want %g, not vouched for", ref, v, want)
				}
			}
		})
	}
	edit := func(t *testing.T, data []byte, row int) []byte {
		t.Helper()
		path := filepath.Join(t.TempDir(), "l.xlsx")
		must(t, os.WriteFile(path, data, 0o644))
		var e fixEditor
		var err error
		if os.Getenv("SHEETS_STREAM") == "never" {
			e, err = OpenEditorData(path, data)
		} else {
			e, err = OpenAuto(path, data)
		}
		must(t, err)
		defer e.Close()
		must(t, e.Set("S", row, 1, input.Parse("1", false)))
		out, err := e.Render()
		must(t, err)
		if _, why, ok := e.Evaluate("S", 6, 2); row > 1 && (ok || !strings.Contains(why, "another workbook")) {
			t.Errorf("B6 after an edit: known %v, %q", ok, why)
		}
		return out
	}
	bothEditors(t, func(t *testing.T) {
		res := checkData(t, "l.xlsx", data)
		still(t, "fixed", res.Data)
		fixedTwice(t, data, res)
		for _, u := range res.Unknown {
			if u.Row == 2 && !(u.Kept && strings.Contains(u.Why, "100") && strings.Contains(u.Why, "another workbook")) {
				t.Errorf("B2: %+v", u)
			}
		}
		now := edit(t, data, 30)
		still(t, "edited", now)
		now = edit(t, now, 31)
		still(t, "edited twice", now)
		if again := checkData(t, "l.xlsx", now); again.Data != nil {
			t.Errorf("then fixed: %+v", again.Changes)
		}
		still(t, "fixed, then edited", edit(t, res.Data, 30))
		// An edit of what they read recalculates them, as Excel would.
		wantResults(t, resultsOf(t, edit(t, now, 1)), `B1=7 B2=3 B4=4 B6=#REF! B8=#REF! B12=? B13=3`)
	})
}

// Rows and columns put in or taken out take every formula off and put it back
// in the full editor (columns always go through it): the results that stay are
// still there after one, an edit elsewhere and a fix.
func TestStaleLinksLines(t *testing.T) {
	cells := map[string]string{"B19": `=IF([1]!Sales[Units]>0,"","x")|""`}
	kept := map[string]grid.Cell{"B19": {Kind: grid.Text}}
	for ref, v := range linkedCells {
		cells[ref] = v
	}
	for ref, n := range map[string]float64{"B2": 100, "B4": 101, "B6": 42, "B10": 1, "B12": 42, "B13": 100, "B15": 9, "B18": 47} {
		kept[ref] = grid.Cell{Kind: grid.Number, Num: n}
	}
	data := linkedParts(t, cells, ` fullCalcOnLoad="1"`)
	type editor interface {
		fixEditor
		InsertRows(string, int, int) error
		DeleteRows(string, int, int) error
		InsertCols(string, int, int) error
		DeleteCols(string, int, int) error
	}
	for _, tt := range []struct {
		name         string
		edit         func(editor) error
		rows, across int // how far the formulas move
	}{
		{"set", func(e editor) error { return e.Set("S", 33, 1, input.Parse("1", false)) }, 0, 0},
		{"rows in below", func(e editor) error { return e.InsertRows("S", 30, 2) }, 0, 0},
		{"rows in above", func(e editor) error { return e.InsertRows("S", 1, 2) }, 2, 0},
		{"rows out", func(e editor) error { return e.DeleteRows("S", 30, 31) }, 0, 0},
		{"rows in another sheet", func(e editor) error { return e.InsertRows("Rates", 9, 1) }, 0, 0},
		{"columns in beside", func(e editor) error { return e.InsertCols("S", 8, 1) }, 0, 0},
		{"columns in before", func(e editor) error { return e.InsertCols("S", 1, 1) }, 0, 1},
		{"columns out", func(e editor) error { return e.DeleteCols("S", 8, 9) }, 0, 0},
	} {
		t.Run(tt.name, func(t *testing.T) {
			bothEditors(t, func(t *testing.T) {
				do := func(data []byte, edit func(editor) error) []byte {
					t.Helper()
					path := filepath.Join(t.TempDir(), "l.xlsx")
					must(t, os.WriteFile(path, data, 0o644))
					var e editor
					var err error
					if os.Getenv("SHEETS_STREAM") == "never" {
						e, err = OpenEditorData(path, data)
					} else {
						e, err = OpenAuto(path, data)
					}
					must(t, err)
					defer e.Close()
					must(t, edit(e))
					out, err := e.Render()
					must(t, err)
					if _, why, ok := e.Evaluate("S", 6+tt.rows, 2+tt.across); ok || !strings.Contains(why, "another workbook") {
						t.Errorf("B6 now: known %v, %q", ok, why)
					}
					return out
				}
				still := func(step string, data []byte) {
					t.Helper()
					wb, err := ReadBytes(data)
					must(t, err)
					for ref, want := range kept {
						r, c, _ := grid.ParseCell(ref)
						v := wb.Sheet("S").Get(r+tt.rows, c+tt.across)
						if !v.Pending || staleOf(v) == nil || *staleOf(v) != want {
							t.Errorf("%s: %s holds %+v, want %+v, not vouched for", step, ref, v, want)
						}
					}
				}
				now := do(data, tt.edit)
				still("edited", now)
				now = do(now, func(e editor) error { return e.Set("S", 36, 1, input.Parse("1", false)) })
				still("then set", now)
				if res := checkData(t, "l.xlsx", now); res.Data != nil {
					t.Errorf("then fixed: %+v", res.Changes)
				}
			})
		})
	}
}

// The list of results a stamp leaves out fits a document property, and takes
// in at least the cells it is given.
func TestUnsureText(t *testing.T) {
	cells := map[cellKey]bool{}
	if got := unsureText(cells); got != "" {
		t.Errorf("none: %q", got)
	}
	add := func(sheet string, r, c int) { cells[keyOf(sheet, r, c)] = true }
	for r := 4; r <= 200; r++ {
		add("Bob's $1 data", r, 3)
	}
	add("S", 2, 2)
	check := func(want string) {
		t.Helper()
		got := unsureText(cells)
		if got != want || len(got) > unsureMost {
			t.Errorf("%q, want %q", got, want)
		}
		b := setStamp(setStamp([]byte(customXML), "old", "S!A1"), strings.Repeat("a", 64), got)
		if n := strings.Count(string(b), stampName); n != 1 {
			t.Errorf("%d stamps: %s", n, b)
		}
		s := &stamp{unsure: got}
		for k := range cells {
			if d := s.doubts(k.sheet); d == nil || !d(k.row, k.col) {
				t.Fatalf("%q vouches for %v", got, k)
			}
		}
	}
	check("'bob''s $1 data'!C4:C200 s!B2")
	if d := (&stamp{unsure: unsureText(cells)}).doubts("S"); d(3, 2) || (&stamp{unsure: "S!B2"}).doubts("T") != nil {
		t.Error("doubts what it was not given")
	}
	for r := 2; r <= 200; r += 2 {
		add("S", r, 5)
	}
	check("'bob''s $1 data'!C4:C200 s!B2:E200")
	for i := range 40 {
		add(fmt.Sprintf("Sheet number %d", i), 1, 1)
	}
	check("*")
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

// The results that stay are still there after the edits that change merges,
// tables, names and sheets, and in a file the guard repairs on the way (D20
// holds an error stored as it is), with the stamp still leaving them out.
func TestStaleLinksOpens(t *testing.T) {
	cells := map[string]string{"D20": "=SEQUENCE(2)|#SPILL!"}
	for ref, v := range linkedCells {
		cells[ref] = v
	}
	kept := map[string]float64{"B2": 100, "B4": 101, "B6": 42, "B10": 1, "B12": 42, "B13": 100, "B15": 9, "B18": 47}
	data := linkedParts(t, cells, ` fullCalcOnLoad="1"`)
	area := grid.Range{R1: 2, C1: 6, R2: 2, C2: 7}
	look := func(w string) func(*Editor) error {
		return func(e *Editor) error {
			l, err := ParseLook([]string{w})
			if err == nil {
				_, err = e.Style("S", area, &l)
			}
			return err
		}
	}
	for _, tt := range []struct {
		name string
		edit func(*Editor) error
	}{
		{"merge", look("merge")},
		{"formats cleared", func(e *Editor) error {
			if err := look("merge")(e); err != nil {
				return err
			}
			_, err := e.ClearRange("S", area, ClearWhat{Formats: true})
			return err
		}},
		{"a table's header", func(e *Editor) error { return e.Set("Rates", 1, 3, input.Parse("Antal", false)) }},
		{"a sheet renamed", func(e *Editor) error { return e.RenameSheet("Rates", "Kurser") }},
	} {
		t.Run(tt.name, func(t *testing.T) {
			e, err := OpenEditorData("l.xlsx", data)
			must(t, err)
			defer e.Close()
			must(t, tt.edit(e))
			now, err := e.Render()
			must(t, err)
			if rs, err := Refusals(now); err != nil || len(rs) > 0 {
				t.Errorf("Excel would not open it: %v %v", rs, err)
			}
			wb, err := ReadBytes(now)
			must(t, err)
			for ref, want := range kept {
				r, c, _ := grid.ParseCell(ref)
				if v := wb.Sheet("S").Get(r, c); !v.Pending || v.Kind != grid.Number || v.Num != want {
					t.Errorf("%s holds %+v, want %g, not vouched for", ref, v, want)
				}
			}
		})
	}
}
