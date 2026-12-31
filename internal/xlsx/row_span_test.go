package xlsx

import (
	"bytes"
	"strings"
	"testing"
)

func TestDropSpansOnColumnEdits(t *testing.T) {
	for _, insert := range []bool{true, false} {
		file := writeBook(t, [][]string{{"k", "v", "total"}, {"a", "1", "2"}})
		rewriteParts(t, file, func(name string, b []byte) []byte {
			if name == "xl/worksheets/sheet1.xml" {
				return bytes.ReplaceAll(b, []byte("<row "), []byte(`<row spans="1:3" `))
			}
			return b
		})
		edit(t, file, func(e *Editor) error {
			if insert {
				return e.InsertCols("Data", 2, 1)
			}
			return e.DeleteCols("Data", 2, 2)
		})
		if strings.Contains(sheetXML(t, file, "xl/worksheets/sheet1.xml"), " spans=") {
			t.Error("left stale row spans")
		}
	}
}
