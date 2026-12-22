package xlsxtest

import (
	"archive/zip"
	"bytes"
	"strings"
	"testing"
)

func TestCheckTypes(t *testing.T) {
	const defaults = `<Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>`
	const notes = `<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"></Override>`
	for _, tc := range []struct {
		name, types string
		parts       []string
		want        string // in the error; "" for none
	}{
		{"typed", defaults + notes, []string{"xl/comments1.xml", "xl/drawings/a.vml", "customXml/item1.xml"}, ""},
		{"in other letters", defaults + notes, []string{"xl/Comments1.xml"}, ""},
		{"notes with no type", defaults + notes, []string{"xl/comments1.xml", "xl/comments2.xml"}, "xl/comments2.xml has no content type"},
		{"an extension with no type", defaults, []string{"xl/media/a.png"}, "xl/media/a.png has no content type"},
		{"a type for nothing", defaults + notes, nil, "a part the file does not hold"},
		{"two types", defaults + notes + notes, []string{"xl/comments1.xml"}, "two types"},
	} {
		var b bytes.Buffer
		zw := zip.NewWriter(&b)
		for _, p := range append([]string{"[Content_Types].xml"}, tc.parts...) {
			w, err := zw.Create(p)
			if err != nil {
				t.Fatal(err)
			}
			if p == "[Content_Types].xml" {
				w.Write([]byte(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` + tc.types + `</Types>`))
			}
		}
		if err := zw.Close(); err != nil {
			t.Fatal(err)
		}
		err := CheckTypes(b.Bytes())
		if tc.want == "" && err != nil || tc.want != "" && (err == nil || !strings.Contains(err.Error(), tc.want)) {
			t.Errorf("%s: %v, want %q", tc.name, err, tc.want)
		}
	}
}
