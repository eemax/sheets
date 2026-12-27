package xlsxtest

import (
	"archive/zip"
	"bytes"
	"testing"
)

func TestSameSpelledOut(t *testing.T) {
	const ns = ` xmlns="main" xmlns:r="http://x/relationships"`
	file := func(sheet, rels string) []byte {
		var b bytes.Buffer
		z := zip.NewWriter(&b)
		for _, p := range [][2]string{{"xl/worksheets/sheet1.xml", sheet}, {"xl/worksheets/_rels/sheet1.xml.rels", rels}} {
			w, err := z.Create(p[0])
			if err == nil {
				_, err = w.Write([]byte(p[1]))
			}
			if err != nil {
				t.Fatal(err)
			}
		}
		if err := z.Close(); err != nil {
			t.Fatal(err)
		}
		return b.Bytes()
	}
	rels := func(id, to string) string {
		return `<Relationships><Relationship Id="` + id + `" Target="` + to + `"/></Relationships>`
	}
	one := file(`<ws`+ns+`><row r="1" hidden="1"><c r="A1" s="2"/><c r="B1"><v>5</v></c></row><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"))
	for name, c := range map[string]struct {
		sheet, rels string
		same        bool
	}{
		"spelled otherwise":                {`<ws` + ns + `><row hidden="true" r="1"><c s="2" r="A1"></c><c r="B1"><v>5</v></c></row><legacy r:id="b"></legacy></ws>`, rels("b", "/xl/notes1.xml"), true},
		"cells and rows of nothing":        {`<ws` + ns + `><row r="1" spans="1:2" hidden="1" ht="0"><c r="A1" s="2"/><c r="B1" t="n"><v>5.0</v></c><c r="C1"/></row><row r="2"/><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"), true},
		"a cell bare of its column's look": {`<ws` + ns + `><cols><col min="3" max="3" style="1"/></cols><row r="1" hidden="1"><c r="A1" s="2"/><c r="B1"><v>5</v></c><c r="C1"/></row><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"), false},
		"another look":                     {`<ws` + ns + `><row r="1" hidden="1"><c r="A1" s="3"/><c r="B1"><v>5</v></c></row><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"), false},
		"a cell less":                      {`<ws` + ns + `><row r="1" hidden="1"><c r="B1"><v>5</v></c></row><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"), false},
		"a blank more":                     {`<ws` + ns + `><row r="1" hidden="1"><c r="A1" s="2"/><c r="B1"><v> 5</v></c></row><legacy r:id="a"/></ws>`, rels("a", "../notes1.xml"), false},
		"another part":                     {`<ws` + ns + `><row r="1" hidden="1"><c r="A1" s="2"/><c r="B1"><v>5</v></c></row><legacy r:id="a"/></ws>`, rels("a", "../notes2.xml"), false},
	} {
		if err := SameSpelledOut(one, file(c.sheet, c.rels)); (err == nil) != c.same {
			t.Errorf("%s: %v", name, err)
		}
	}
	sheet := `<ws` + ns + `><sheetData/></ws>`
	if err := SameSpelledOut(file(sheet, ""), file("<?xml version=\"1.0\"?>\n"+sheet, "")); err != nil {
		t.Error(err)
	}
	header := func(contents string) []byte {
		return file(`<ws`+ns+`><headerFooter>`+contents+`</headerFooter></ws>`, rels("a", "x"))
	}
	if err := SameSpelledOut(header(""), header("<oddHeader></oddHeader><oddFooter/>")); err != nil {
		t.Error(err)
	}
	if err := SameSpelledOut(header(""), header("<oddHeader> </oddHeader>")); err == nil {
		t.Error("lost a blank that was part of the header")
	}
	text := func(attrs, s string) []byte {
		return file(`<ws`+ns+`><row r="1"><c r="A1" t="inlineStr"><is><t`+attrs+`>`+s+`</t></is></c></row></ws>`, rels("a", "x"))
	}
	if err := SameSpelledOut(text("", "a"), text(` xml:space="preserve"`, "a")); err != nil {
		t.Errorf("a text without outer blanks: %v", err)
	}
	if err := SameSpelledOut(text("", " a"), text(` xml:space="preserve"`, " a")); err == nil {
		t.Error("a text whose blank Excel drops is taken for one it keeps")
	}
	// A number after the last cell, in a rule, is none of a shared text.
	book := func(cell, texts string) []byte {
		var b bytes.Buffer
		z := zip.NewWriter(&b)
		for _, p := range [][2]string{{"xl/worksheets/sheet1.xml", `<ws` + ns + `><row r="1"><c r="A1" ` + cell + `</c></row><formula1>0</formula1></ws>`}, {"xl/sharedStrings.xml", texts}} {
			w, err := z.Create(p[0])
			if err == nil {
				_, err = w.Write([]byte(p[1]))
			}
			if err != nil {
				t.Fatal(err)
			}
		}
		if err := z.Close(); err != nil {
			t.Fatal(err)
		}
		return b.Bytes()
	}
	if err := SameSpelledOut(book(`t="s"><v>0</v>`, `<sst`+ns+`><si><t>Item</t></si></sst>`), book(`t="inlineStr"><is><t>Item</t></is>`, `<sst`+ns+`></sst>`)); err != nil {
		t.Errorf("a rule's number after a shared text: %v", err)
	}
}
