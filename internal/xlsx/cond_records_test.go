package xlsx

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/xuri/excelize/v2"
)

func auditBook(t *testing.T, edit func(f *excelize.File)) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "b.xlsx")
	f := excelize.NewFile()
	f.SetSheetName("Sheet1", "D")
	for row := 1; row <= 14; row++ {
		for col := 1; col <= 6; col++ {
			if row == 1 || col != 4 {
				f.SetCellValue("D", grid.CellName(row, col), map[bool]any{true: fmt.Sprint("H", col), false: row*col%7 + 1}[row == 1])
			}
		}
	}
	if err := f.AddTable("D", &excelize.Table{Range: "A1:C9", Name: "T"}); err != nil {
		t.Fatal(err)
	}
	edit(f)
	if err := f.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func auditOpen(t *testing.T, path string) *Editor {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	e, err := OpenEditorData(path, data)
	if err != nil {
		t.Fatal(err)
	}
	return e
}

var auditTable = grid.Range{R1: 1, C1: 1, R2: 9, C2: 3}

// A data bar with Excel 2010's part keeps both parts reading the same cell when it
// parts: Excel draws from the 2010 one.
func TestAuditBarsExtensionFollows(t *testing.T) {
	path := auditBook(t, func(f *excelize.File) {
		if err := f.SetConditionalFormat("D", "B2:E9", []excelize.ConditionalFormatOptions{{Type: "data_bar", Criteria: "=",
			MinType: "num", MinValue: "0", MaxType: "formula", MaxValue: "$B$6", BarColor: "#638EC6", BarSolid: true}}); err != nil {
			t.Fatal(err)
		}
	})
	e := auditOpen(t, path)
	// excelize writes no formula in the 2010 part: give it Excel's.
	sec := e.patches.conds["D"]
	if len(sec.ext) != 1 {
		t.Fatalf("%d parts of 2010", len(sec.ext))
	}
	sec.ext[0] = []byte(strings.Replace(string(sec.ext[0]), `<x14:cfvo type="autoMax"></x14:cfvo>`, `<x14:cfvo type="formula"><xm:f>$B$6</xm:f></x14:cfvo>`, 1))
	if err := e.DeleteTableRows("D", auditTable, 3, 3); err != nil {
		t.Fatal(err)
	}
	sec = e.patches.conds["D"]
	for _, el := range sec.blocks {
		if !strings.Contains(string(el), `val="$B$5"`) {
			t.Errorf("the rule: %s", el)
		}
	}
	for _, el := range sec.ext {
		if !strings.Contains(string(el), `<xm:f>$B$5</xm:f>`) {
			t.Errorf("its 2010 part: %s", el)
		}
	}
}

// A rule sheets cond made whose text grows past what a name's comment holds as it
// parts loses its record: somebody has to say so, for fmt then strips the rule.
func TestAuditLongRecordParts(t *testing.T) {
	path := auditBook(t, func(*excelize.File) {})
	e := auditOpen(t, path)
	f := "=OR($B9>90"
	for i := 0; len(f) < 226; i++ {
		f += fmt.Sprintf(",$B9=%d", 100+i)
	}
	f += ",$E9=1)"
	args := []string{f, "bold"}
	if _, err := e.Cond("D", grid.Range{R1: 9, C1: 1, R2: 12, C2: 5}, args); err != nil {
		t.Fatal(err)
	}
	if n := len(e.condRecords("D")); n != 1 {
		t.Fatalf("%d records before", n)
	}
	if err := e.InsertTableRows("D", auditTable, 5, 1); err != nil {
		t.Fatal(err)
	}
	rules, recs := len(e.patches.conds["D"].blocks), len(e.condRecords("D"))
	if rules != 2 || recs != 0 {
		t.Fatalf("%d rules and %d records of them", rules, recs)
	}
	if len(e.did) != 2 || !strings.Contains(e.did[0], "sheets fmt will take it off") {
		t.Errorf("the word on them: %q", e.did)
	}
}

// Excel saves the rules over the same cells in one element. They part together, and
// so must their records: fmt takes off a rule whose cells no record names.
func TestAuditRecordsOfOneElement(t *testing.T) {
	path := auditBook(t, func(*excelize.File) {})
	e := auditOpen(t, path)
	r := grid.Range{R1: 2, C1: 1, R2: 9, C2: 5}
	for _, args := range [][]string{{"top 3", "fill=lightgreen"}, {"=$B2>2", "bold"}} {
		if _, err := e.Cond("D", r, args); err != nil {
			t.Fatal(err)
		}
	}
	sec := e.patches.conds["D"]
	one := strings.Replace(string(sec.blocks[0]), "</conditionalFormatting>", "", 1)
	two := string(sec.blocks[1])
	sec.blocks = [][]byte{[]byte(one + two[strings.Index(two, "<cfRule"):])} // as Excel saves them
	if err := e.DeleteTableRows("D", auditTable, 3, 3); err != nil {
		t.Fatal(err)
	}
	for _, el := range e.patches.conds["D"].blocks {
		rs, recs := sqrefRanges(condSqref(el)), 0
		for _, rec := range e.condRecords("D") {
			if sameCells(rec.Areas, rs) {
				recs++
			}
		}
		if n := len(cfRuleEl.FindAll(el, -1)); n != recs {
			t.Errorf("%s: %d rules, %d records", condSqref(el), n, recs)
		}
	}
}

// partsAgree wants each rule of a sheet with what Excel 2010's part has of it over the
// same cells, reading the same ones.
func partsAgree(t *testing.T, what string, sec *condSection) {
	t.Helper()
	refs := func(el []byte) (out []string) {
		for _, f := range elFormulas(el) {
			if strings.Contains(f, "$") {
				out = append(out, f)
			}
		}
		return out
	}
	for k, i := range sec.partsIn() {
		if i < 0 {
			t.Errorf("%s: %s is of no rule", what, sec.ext[k])
			continue
		}
		if a, b := condSqref(sec.blocks[i]), condSqref(sec.ext[k]); a != b {
			t.Errorf("%s: a rule on %s, its other part on %s", what, a, b)
		}
		if a, b := refs(sec.blocks[i]), refs(sec.ext[k]); !slices.Equal(a, b) {
			t.Errorf("%s: a rule on %s reads %v, its other part %v", what, condSqref(sec.blocks[i]), a, b)
		}
	}
}

// Bars, icons and scales, each with an Excel 2010 part that reads cells: both go the
// same way however the cells move.
func TestPartsOfRulesReadTheSame(t *testing.T) {
	const id = "{5EE75000-0000-4000-8000-0000000000AA}"
	kinds := map[string][2]string{
		"bars": {`<cfRule type="dataBar" priority="1"><dataBar><cfvo type="num" val="0"/><cfvo type="formula" val="%s"/><color rgb="FF638EC6"/></dataBar>`,
			`<x14:cfRule type="dataBar" id="` + id + `"><x14:dataBar><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="formula"><xm:f>%s</xm:f></x14:cfvo></x14:dataBar></x14:cfRule>`},
		"icons": {`<cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="formula" val="%s"/><cfvo type="percent" val="67"/></iconSet>`,
			`<x14:cfRule type="iconSet" id="` + id + `"><x14:iconSet iconSet="3Triangles"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="formula"><xm:f>%s</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>`},
		"scale": {`<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="formula" val="%s"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale>`,
			`<x14:cfRule type="colorScale" id="` + id + `"><x14:colorScale><x14:cfvo type="min"/><x14:cfvo type="formula"><xm:f>%s</xm:f></x14:cfvo></x14:colorScale></x14:cfRule>`},
	}
	edits := map[string]func(e *Editor) error{
		"a table row out": func(e *Editor) error { return e.DeleteTableRows("D", auditTable, 3, 3) },
		"table rows in":   func(e *Editor) error { return e.InsertTableRows("D", auditTable, 4, 2) },
		"at the top":      func(e *Editor) error { return e.InsertTableRows("D", auditTable, 2, 1) },
		"sheet rows in":   func(e *Editor) error { return e.InsertRows("D", 3, 2) },
		"sheet rows out":  func(e *Editor) error { return e.DeleteRows("D", 3, 4) },
		"rules taken off": func(e *Editor) error { _, err := e.ClearCond("D", &grid.Range{R1: 2, C1: 2, R2: 4, C2: 3}); return err },
		"cells copied": func(e *Editor) error {
			_, err := e.CopyRange("D", grid.Range{R1: 2, C1: 5, R2: 5, C2: 5}, "D", grid.Range{R1: 11, C1: 5, R2: 11, C2: 5}, CopyOptions{})
			return err
		},
		"its limit moved": func(e *Editor) error {
			_, err := e.MoveRange("D", grid.Range{R1: 12, C1: 6, R2: 12, C2: 6}, "D", grid.Range{R1: 14, C1: 6, R2: 14, C2: 6})
			return err
		},
		"some cells moved": func(e *Editor) error {
			_, err := e.MoveRange("D", grid.Range{R1: 4, C1: 5, R2: 6, C2: 5}, "D", grid.Range{R1: 12, C1: 5, R2: 12, C2: 5})
			return err
		},
	}
	for kind, xml := range kinds {
		for _, limit := range []string{"$B$6", "$F$12"} {
			for _, beside := range []bool{false, true} { // another rule in the element, by relative cells
				for what, edit := range edits {
					e := auditOpen(t, auditBook(t, func(*excelize.File) {}))
					main := `<conditionalFormatting sqref="B2:E9">` + fmt.Sprintf(xml[0], limit) +
						`<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>` + id + `</x14:id></ext></extLst></cfRule>`
					if beside {
						main += `<cfRule type="expression" priority="2"><formula>B2&lt;B1</formula></cfRule>`
					}
					sec := e.condsOf("D")
					sec.blocks = [][]byte{[]byte(main + `</conditionalFormatting>`)}
					sec.ext = [][]byte{[]byte(`<x14:conditionalFormatting>` + fmt.Sprintf(xml[1], limit) + `<xm:sqref>B2:E9</xm:sqref></x14:conditionalFormatting>`)}
					name := fmt.Sprintf("%s by %s, beside another %v, %s", kind, limit, beside, what)
					if err := edit(e); err != nil {
						t.Errorf("%s: %v", name, err)
						continue
					}
					sec = e.patches.conds["D"]
					if len(sec.ext) == 0 || beside && bytes.Contains(bytes.Join(sec.blocks, nil), []byte("$B1&")) {
						t.Errorf("%s: lost", name)
					}
					if beside { // its reading goes with the element: only the limits are held here
						for i, el := range sec.blocks {
							sec.blocks[i] = regexp.MustCompile(`<cfRule type="expression".*?</cfRule>`).ReplaceAll(el, nil)
						}
					}
					partsAgree(t, name, sec)
				}
			}
		}
	}
}
