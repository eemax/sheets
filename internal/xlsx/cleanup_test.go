package xlsx

import (
	"bytes"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

func TestUnusedLinkValues(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "=[1]Rates!A3|\"apple\""}, "")
	data = patchZip(t, data, "xl/workbook.xml", func(s string) string {
		return strings.Replace(s, `<definedName name="Euro">[1]Rates!$A$2</definedName>`, "", 1)
	})
	bothEditors(t, func(t *testing.T) {
		check := func(b []byte, want bool) {
			t.Helper()
			o, err := openPackage(b)
			must(t, err)
			for k := range o.p.files {
				b, err := o.p.raw(k)
				must(t, err)
				if bytes.Contains(b, []byte("apple")) && !want {
					t.Errorf("old value in %s", k)
				}
				if k == "xl/externallinks/externallink2.xml" && want && !bytes.Contains(b, []byte("apple")) {
					t.Error("lost live cache")
				}
			}
		}
		live, _, err := Guard(data, editedBy(t, data, awayFrom))
		must(t, err)
		check(live, true)
		after := editedBy(t, live, func(e fixEditor) error { return e.Set("S", 1, 1, input.Parse("1", false)) })
		out, _, err := Guard(live, after)
		must(t, err)
		check(out, false)
	})
}

// A producer can leave unused rich text and stale sheet titles. Opening
// alone is byte preserving. Save collects them without losing live rich
// text, even after a comment forces a switch of XML readers.
func TestLeftoversFromAnotherWriter(t *testing.T) {
	f := excelize.NewFile()
	defer f.Close()
	must(t, f.SetCellStr("Sheet1", "A1", "alive"))
	buf, err := f.WriteToBuffer()
	must(t, err)
	data := patchZip(t, buf.Bytes(), "xl/sharedStrings.xml", func(s string) string {
		s = strings.Replace(s, "<si>", "<si><r>", 1)
		return strings.Replace(s, "</si>", "</r></si><!--keep--><si><r><t>expired</t></r></si>", 1)
	})
	data = patchZip(t, data, "docProps/app.xml", func(string) string {
		return `<Properties xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><vt:vector size="4"><vt:variant><vt:lpstr>Named Ranges</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant><vt:variant><vt:lpstr>Blad</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="3"><vt:lpstr>NamedPart</vt:lpstr><vt:lpstr>Sheet1</vt:lpstr><vt:lpstr>expired</vt:lpstr></vt:vector></TitlesOfParts></Properties>`
	})
	same, _, err := Guard(data, data)
	must(t, err)
	if !bytes.Equal(same, data) {
		t.Fatal("changed on open")
	}
	out, _, err := Guard(nil, data)
	must(t, err)
	o, err := openPackage(out)
	must(t, err)
	for key, want := range map[string]string{"xl/sharedstrings.xml": "<si><r><t>alive</t></r></si><!--keep--><si></si>", "docprops/app.xml": "NamedPart</vt:lpstr><vt:lpstr>Sheet1"} {
		b, err := o.p.raw(key)
		must(t, err)
		if bytes.Contains(b, []byte("expired")) || !bytes.Contains(b, []byte(want)) {
			t.Errorf("%s: %s", key, b)
		}
	}
}
