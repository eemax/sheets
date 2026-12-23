package xlsx

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"io"
	"strings"
	"testing"
)

// sheetOfRows is the XML of a sheet of many rows, and each of them.
func sheetOfRows(rows, cols int, end string) (head string, row []string, tail string) {
	for r := 1; r <= rows; r++ {
		var b strings.Builder
		fmt.Fprintf(&b, `<row r="%d">`, r)
		for c := 0; c < cols; c++ {
			fmt.Fprintf(&b, `<c><v>%d</v></c>`, r*7919+c)
		}
		row = append(row, b.String()+end)
	}
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" + `<worksheet><sheetData>`, row, `</sheetData><mergeCells/></worksheet>`
}

// Whatever rows are kept, a copy is the sheet to the byte without the others:
// over several fillings of the buffer, which end anywhere in a row.
func TestRowsOnlyAnyWindow(t *testing.T) {
	for _, size := range []struct{ rows, cols, step int }{{3000, 12, 1}, {600, 150, 1}, {40, 9000, 1}} {
		head, row, tail := sheetOfRows(size.rows, size.cols, "</row>")
		all := head + strings.Join(row, "") + tail
		for from := 0; from+5 <= size.rows; from += size.step {
			keep := map[int]bool{1: from%2 == 0} // the row before the first left out, or not
			want := head
			if keep[1] && from > 0 {
				want += row[0]
			}
			for r := from; r < from+5; r++ {
				keep[r+1] = true
			}
			want += strings.Join(row[from:from+5], "") + tail
			var out bytes.Buffer
			cut, err := copyRows(&out, strings.NewReader(all), keep)
			if err != nil || !cut {
				t.Fatalf("%d columns, rows from %d: cut %v, %v", size.cols, from+1, cut, err)
			}
			if out.String() != want {
				t.Fatalf("%d columns, rows from %d: %d bytes, want %d:\n%.300q", size.cols, from+1, out.Len(), len(want), out.String())
			}
		}
	}
}

// Where the end of a row cannot be told, the rows are not cut.
func TestRowsOnlyOdd(t *testing.T) {
	head, row, tail := sheetOfRows(30, 3, "</row>")
	plain := head + strings.Join(row, "") + tail
	for name, all := range map[string]string{
		"an end of its own": strings.Replace(plain, "</row>", "</row >", 1),
		"every end":         strings.ReplaceAll(plain, "</row>", "</row >"),
		"a comment":         strings.Replace(plain, "</row>", "<!-- </row> --></row>", 1),
		"no number":         strings.Replace(plain, `<row r="9">`, `<row>`, 1),
		"cut off":           plain[:len(plain)/2],
	} {
		if _, err := copyRows(io.Discard, strings.NewReader(all), map[int]bool{20: true}); !errors.Is(err, errOdd) {
			t.Errorf("%s: %v", name, err)
		}
	}
}

// RowsOnly says whether it left anything out.
func TestRowsOnlySaysSo(t *testing.T) {
	var buf bytes.Buffer
	z := zip.NewWriter(&buf)
	head, row, tail := sheetOfRows(9, 3, "</row>")
	for name, text := range map[string]string{
		"xl/workbook.xml":            `<workbook xmlns:r="r"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		"xl/_rels/workbook.xml.rels": `<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
		"xl/worksheets/sheet1.xml":   head + strings.Join(row, "") + tail,
	} {
		w, err := z.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		io.WriteString(w, text)
	}
	z.Close()
	for _, c := range []struct {
		to  int
		cut bool
	}{{9, false}, {8, true}} {
		keep := SheetRows{}
		keep.Add("Data", 1, c.to)
		if data, cut := RowsOnly(buf.Bytes(), keep); cut != c.cut || !cut && !bytes.Equal(data, buf.Bytes()) {
			t.Errorf("rows 1 to %d: cut %v", c.to, cut)
		}
	}
}
