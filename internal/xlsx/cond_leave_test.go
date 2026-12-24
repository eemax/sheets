package xlsx

import (
	"bytes"
	"encoding/xml"
	"fmt"
	"github.com/xuri/excelize/v2"
	"os"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// paintedAs draws what a sheet's rules show, a line of fills to a row.
func paintedAs(t *testing.T, path, sheet string, r grid.Range) map[[2]int]string {
	t.Helper()
	data, err := os.ReadFile(path)
	must(t, err)
	rules, err := SheetRules(data, sheet)
	must(t, err)
	wb, err := ReadBytes(data)
	must(t, err)
	p := Paint(wb, rules, sheet, r)
	out := map[[2]int]string{}
	for row := r.R1; row <= r.R2; row++ {
		for col := r.C1; col <= r.C2; col++ {
			c := p.At(row, col)
			if len(c.Unknown) > 0 {
				t.Fatalf("%s cannot be told: %s", grid.CellName(row, col), p.Why(c.Unknown[0]))
			}
			bold := c.Look.Bold != nil && *c.Look.Bold
			out[[2]int{row, col}] = fmt.Sprint(c.Look.Fill, bold)
		}
	}
	return out
}

// Whichever cells leave, they show nothing of the rules and every other cell
// shows what it did, also once fmt has laid the recorded rules again.
func TestCondLeavesTheRest(t *testing.T) {
	for _, gone := range []string{"A2", "B3:B4", "A2:C3", "A2:A7", "C2:C7", "A1:B4", "A7:C7", "C2", "B5:F9", "A2:B2"} {
		path := writeBook(t, [][]string{
			{"Item", "Units", "Price"}, {"a", "5", "3"}, {"b", "2", "4"}, {"c", "9", "1"},
			{"d", "1", "10"}, {"e", "7", "8"}, {"f", "3", "6"},
		})
		change(t, path, func(e *Editor) {
			for _, c := range [][]string{
				{"A2:C7", "=$B2>4", "fill=yellow"},
				{"B2:C7", "=B2>A$2", "bold"},
				{"B2:C7", "=B2<$C3", "fill=red"},
				{"A2:C7", "=MOD(ROW(),3)=0", "fill=green"},
			} {
				_, err := e.Cond("Data", rng(c[0]), c[1:])
				must(t, err)
			}
		})
		all := rng("A1:F9")
		was := paintedAs(t, path, "Data", all)
		change(t, path, func(e *Editor) {
			r := rng(gone)
			_, err := e.ClearCond("Data", &r)
			must(t, err)
		})
		check := func(when string) {
			for at, now := range paintedAs(t, path, "Data", all) {
				want := was[at]
				if rng(gone).Contains(at[0], at[1]) {
					want = "false"
				}
				now = strings.Replace(now, "F3F4F6", "", 1) // fmt's own banding, under the rest
				if now != want {
					t.Errorf("%s left, %s: %s shows %q, want %q", gone, when, grid.CellName(at[0], at[1]), now, want)
				}
			}
		}
		check("before fmt")
		format(t, path)
		check("after fmt")
	}
}

// Data bars keep their two halves, in the sheet and in its extension, on the
// same cells; a PivotTable's own rule keeps cells it would be laid on again.
func TestCondLeavesBarsAndPivots(t *testing.T) {
	path := writeBook(t, [][]string{{"Units"}, {"1"}, {"2"}, {"3"}, {"4"}})
	change(t, path, func(e *Editor) {
		_, err := e.Cond("Data", rng("A2:A5"), []string{"bars"})
		must(t, err)
		n, err := e.ClearCond("Data", &grid.Range{R1: 3, C1: 1, R2: 3, C2: 1})
		must(t, err)
		if n != (CondCleared{Left: 1}) {
			t.Errorf("A3: %+v", n)
		}
	})
	x := sheetXML(t, path, dataPart)
	if !strings.Contains(x, `sqref="A2 A4:A5"`) || strings.Contains(x, "x14:dataBar") && !strings.Contains(x, "<xm:sqref>A2 A4:A5</xm:sqref>") {
		t.Errorf("the halves of a data bar are on different cells:\n%s", x)
	}
	change(t, path, func(e *Editor) {
		sec := e.patches.conds["Data"]
		for i, b := range sec.blocks {
			sec.blocks[i] = []byte(strings.Replace(string(b), "<conditionalFormatting ", `<conditionalFormatting pivot="1" `, 1))
		}
		n, err := e.ClearCond("Data", &grid.Range{R1: 4, C1: 1, R2: 4, C2: 1})
		must(t, err)
		if n != (CondCleared{Pivots: 1}) {
			t.Errorf("a PivotTable's rule: %+v", n)
		}
	})
}

// What is said of a look painted over, and what is not.
func TestPaintedOver(t *testing.T) {
	path := writeBook(t, [][]string{{"Item", "Units"}, {"a", "5"}, {"b", "2"}, {"c", "9"}, {"d", "1"}})
	change(t, path, func(e *Editor) {
		for _, c := range [][]string{{"B2:B5", "> 4", "fill=yellow"}, {"B2:B5", "< 2", "bold"}, {"A2:A5", "=NOW()>B2", "fill=red"}, {"A2:A5", "=INDIRECT(B2)>1", "fill=red"}} {
			_, err := e.Cond("Data", rng(c[0]), c[1:])
			must(t, err)
		}
	})
	data, err := os.ReadFile(path)
	must(t, err)
	for _, c := range []struct{ on, look, want string }{
		{"B2:B5", "fill=red", "4: 2 #FFFF00"},
		{"B1:B9", "fill=red", "9: 2 #FFFF00"},
		{"B2:B5", "fill=yellow", ""}, // as the rule has it
		{"B2:B5", "nobold", "4: 1 bold"},
		{"B2:B5", "bold", ""},
		{"B2:B5", "fill=red nobold", "4: 2 #FFFF00, 1 bold"},
		{"B2:B5", "fill=red color=blue align=left", "4: 2 #FFFF00"},
		{"B3", "fill=red", ""},
		{"B2:B5", "align=left", ""},
	} {
		got := ""
		cov, err := PaintedOver(data, nil, []Styled{{"Data", []grid.Range{rng(c.on)}, *look(t, c.look)}})
		must(t, err)
		for _, x := range cov {
			var shows []string
			for _, s := range x.Shows {
				shows = append(shows, fmt.Sprintf("%d %s", s.N, s.What))
			}
			got += fmt.Sprintf("%d: %s", x.Cells, strings.Join(shows, ", "))
		}
		if got != c.want {
			t.Errorf("%s %s: %q, want %q", c.on, c.look, got, c.want)
		}
	}
}

// Cells a merge hides show nothing: only where its first cell is styled does it.
func TestPaintedOverMerged(t *testing.T) {
	path := writeBook(t, [][]string{{"Item", "Units"}, {"a", "5"}, {"b", "2"}, {"c", "9"}, {"d", "1"}})
	change(t, path, func(e *Editor) {
		must(t, e.f.MergeCell("Data", "A3", "B5"))
		_, err := e.Cond("Data", rng("A1:B5"), []string{"=MOD(ROW(),2)=1", "fill=yellow"})
		must(t, err)
	})
	data, err := os.ReadFile(path)
	must(t, err)
	for on, want := range map[string]string{"B4:B5": "", "B3": "", "A3": "1 of 1", "A1:B5": "3 of 5", "A1:B4": "3 of 5", "B1:B5": "1 of 2"} {
		cov, err := PaintedOver(data, nil, []Styled{{"Data", []grid.Range{rng(on)}, *look(t, "fill=red")}})
		must(t, err)
		got := ""
		if len(cov) > 0 {
			got = fmt.Sprintf("%d of %d", cov[0].Shows[0].N, cov[0].Cells)
		}
		if got != want {
			t.Errorf("%s: %q, want %q", on, got, want)
		}
	}
}

// Rules that only Excel 2010 and later know are counted like the others, and one
// told of in two parts once.
func TestClearNewerConds(t *testing.T) {
	const newer = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>` +
		`<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{00000001-0000-4000-9000-000000000001}"><xm:f>$B2&gt;5</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>A2:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
	for _, c := range []struct {
		on   string
		bars bool
		want CondCleared
	}{
		{"A2:B5", false, CondCleared{Removed: 1}}, {"", false, CondCleared{Removed: 1}}, {"B2", false, CondCleared{Left: 1}},
		{"D9", false, CondCleared{}}, {"A2:B5", true, CondCleared{Removed: 1}}, {"", true, CondCleared{Removed: 1}},
	} {
		path := writeBook(t, [][]string{{"Item", "Units"}, {"a", "5"}, {"b", "2"}, {"c", "9"}, {"d", "1"}})
		change(t, path, func(e *Editor) {
			if c.bars { // which Excel 2010 draws by more in a second part
				must(t, e.f.beside().SetConditionalFormat("Data", "A2:B5", []excelize.ConditionalFormatOptions{{Type: "data_bar", Criteria: "=", MinType: "min", MaxType: "max", BarColor: "#638EC6", BarSolid: true}}))
			}
		})
		data, err := os.ReadFile(path)
		must(t, err)
		if !c.bars {
			p, err := openParts(data)
			must(t, err)
			sheet, err := p.p.read("xl/worksheets/sheet1.xml")
			must(t, err)
			p.put("xl/worksheets/sheet1.xml", bytes.Replace(sheet, []byte("</worksheet>"), []byte(newer+"</worksheet>"), 1))
			data, err = p.file()
			must(t, err)
		}
		e, err := OpenEditorData("b.xlsx", data)
		must(t, err)
		var r *grid.Range
		if c.on != "" {
			x := rng(c.on)
			r = &x
		}
		got, err := e.ClearCond("Data", r)
		must(t, err)
		if got != c.want {
			t.Errorf("%q, bars %v: %+v, want %+v", c.on, c.bars, got, c.want)
		}
		e.Close()
	}
}

// TestRuleLooks: a rule's gradient, pattern and underline are what a cell's own are.
func TestRuleLooks(t *testing.T) {
	const ns = `<dxf xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
	for in, want := range map[string]RuleLook{
		`<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>`: {Fill: "800080", Pattern: "gradient"},
		`<fill><patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>`:                                        {Fill: "FF4040", Pattern: "darkGray"},
		`<fill><patternFill patternType="lightUp"/></fill>`:                                  {Fill: "BFBFBF", Pattern: "lightUp"},
		`<fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill>`:                  {Fill: "00FF00"},
		`<fill><patternFill patternType="darkUp"><fgColor theme="77"/></patternFill></fill>`: {Fill: "?", Pattern: "darkUp"},
		`<font><u val="double"/></font>`:                                                     {Under: ptr(true), Line: "double"},
		`<font><u/></font>`:                                                                  {Under: ptr(true), Line: "single"},
		`<font><u val="none"/></font>`:                                                       {Under: ptr(false)},
	} {
		var d xDxf
		must(t, xml.Unmarshal([]byte(ns+in+`</dxf>`), &d))
		got, why := d.look(readThemeColors(nil, nil))
		if !reflect.DeepEqual(got, want) || (got.Fill == "?") != (why != "") {
			t.Errorf("%s: %+v (%s), want %+v", in, got, why, want)
		}
	}
}
