package xlsx

import (
	"os"
	"strings"
	"testing"

	"golang.org/x/text/encoding/unicode"
)

func asUTF16(t *testing.T, s string, order unicode.Endianness) string {
	t.Helper()
	b, err := unicode.UTF16(order, unicode.UseBOM).NewEncoder().String(`<?xml version="1.0" encoding="UTF-16"?>` + s)
	must(t, err)
	return b
}

func TestOpaqueXMLTravelsUnchanged(t *testing.T) {
	file := fixture(t, "tables.xlsx")
	opaque := map[string]string{
		"customXml/item1.xml":    asUTF16(t, "<r>🍐</r>", unicode.LittleEndian),
		"customXml/item2.xml":    "<?xml version='1.0' encoding='windows-1252'?><r>caf\xe9</r>",
		"customXml/item3.xml":    `<?xml version="1.0"?><!DOCTYPE r [<!ENTITY e "x">]><r>&e;</r>`,
		"customXml/item4.xml":    `<?xml version="1.1"?><r k="a>b"/>`,
		"xl/embeddings/item.xml": `<?xml version="1.1"?><r/>`,
	}
	for name, text := range opaque {
		addPart(t, file, name, text)
	}
	full, stream, _ := both(t, file, []editOp{{kind: "set", sheet: "Sales", row: 2, col: 2, value: "7"}})
	for _, out := range []string{full, stream} {
		for name, text := range opaque {
			if got := sheetXML(t, out, name); got != text {
				t.Errorf("%s changed %s: %q", out, name, got)
			}
		}
	}
}

// Reading the table for check is not enough. Both editors need its
// decoded text to enlarge it when adding rows.
func TestEncodedXMLFollowsRows(t *testing.T) {
	const part = "xl/tables/table1.xml"
	for _, encoding := range []string{"little", "big", "windows-1252"} {
		t.Run(encoding, func(t *testing.T) {
			file := fixture(t, "tables.xlsx")
			encode := func(text string) string {
				switch encoding {
				case "little":
					return asUTF16(t, text, unicode.LittleEndian)
				case "big":
					return asUTF16(t, text, unicode.BigEndian)
				default:
					return "<?xml version='1.0' encoding='windows-1252'?><!--caf\xe9-->" + text
				}
			}
			var body string
			rewritePart(t, file, part, func(s string) string {
				body = s[strings.Index(s, "<table "):]
				return encode(body)
			})
			full, stream, _ := both(t, file, []editOp{{kind: "insert", sheet: "Sales", row: 3, n: 2}})
			for _, out := range []string{full, stream} {
				if ref, _, _ := tableState(t, out); ref != "A1:C7" {
					t.Errorf("%s has table %s", out, ref)
				}
			}
			rewritePart(t, file, part, func(string) string { return encode(body[:strings.LastIndex(body, "</")]) })
			b, err := os.ReadFile(file)
			must(t, err)
			wb, err := ReadBytes(b)
			must(t, err)
			if err := Damage(wb); err == nil || !strings.Contains(err.Error(), part) {
				t.Errorf("cut table: %v", err)
			}
		})
	}
}

func TestVMLLineBreaks(t *testing.T) {
	for _, end := range []string{"</font></div></xml>", "</font></div>", "</div></xml>"} {
		b := []byte("<xml><div><font>A<br>B<br/>C<br></br>D" + end)
		for _, vml := range []bool{true, false} {
			err := checkPart(scannerOf(b), vml)
			if (err == nil) != (vml && end == "</font></div></xml>") {
				t.Errorf("VML %t %s: %v", vml, b, err)
			}
		}
	}
}

func TestUnsupportedPartEncoding(t *testing.T) {
	file := fixture(t, "tables.xlsx")
	rewritePart(t, file, "xl/tables/table1.xml", func(s string) string {
		return `<?xml version="1.0" encoding="unknown-encoding"?>` + s[strings.Index(s, "<table "):]
	})
	data, err := os.ReadFile(file)
	must(t, err)
	wb, err := ReadBytes(data)
	must(t, err)
	if err := Damage(wb); err == nil || !strings.Contains(err.Error(), "unsupported XML encoding") || strings.Contains(err.Error(), "Repair") {
		t.Errorf("missing encoding diagnosis: %v", err)
	}
}
