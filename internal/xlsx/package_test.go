package xlsx

import (
	"fmt"
	"maps"
	"strings"
	"testing"
)

// Which sheets a workbook has is asked many times in an edit, and each style laid is
// recorded in a name: a thousand names may not make it dearer. What stands around them,
// and where they are not written plainly, does not matter to the answer.
func TestSheetsWithoutNames(t *testing.T) {
	book := func(names string) *pkg {
		return pkgOf([]zipPart{
			{name: "_rels/.rels", data: []byte(`<Relationships><Relationship Id="r1" Type="x/officeDocument" Target="xl/workbook.xml"/></Relationships>`)},
			{name: "xl/_rels/workbook.xml.rels", data: []byte(`<Relationships><Relationship Id="r1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="x/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`)},
			{name: "xl/workbook.xml", data: []byte(`<workbook xmlns:r="r"><sheets><sheet name="A" sheetId="1" r:id="r1"/><sheet name="B &amp; C" sheetId="2" r:id="r2"/></sheets>` + names + `<calcPr calcId="1"/></workbook>`)},
		})
	}
	want := map[string]string{"A": "xl/worksheets/sheet1.xml", "B & C": "xl/worksheets/sheet2.xml"}
	many := func(n int) string {
		var b strings.Builder
		for i := range n {
			fmt.Fprintf(&b, `<definedName name="n%d" hidden="1" comment="c">A!$A$%d</definedName>`, i, i+1)
		}
		return b.String()
	}
	for _, names := range []string{"", "<definedNames/>", "<definedNames>" + many(3) + "</definedNames>", "<definedNames >" + many(3) + "</definedNames >",
		"<!-- <definedNames> --><definedNames>" + many(3) + "</definedNames>", "<definedNames>" + many(1) + "</definedNames><definedNames>" + many(1) + "</definedNames>"} {
		if _, _, got, err := book(names).workbookParts(); err != nil || !maps.Equal(got, want) {
			t.Errorf("with %s: %v, %v", names, got, err)
		}
	}
	costs := func(n int) float64 {
		p := book("<definedNames>" + many(n) + "</definedNames>")
		return testing.AllocsPerRun(5, func() {
			if _, _, _, err := p.workbookParts(); err != nil {
				t.Fatal(err)
			}
		})
	}
	if few, much := costs(1), costs(1000); much > 2*few {
		t.Errorf("the sheets of a workbook with 1000 names take %v allocations, with one %v", much, few)
	}
}
