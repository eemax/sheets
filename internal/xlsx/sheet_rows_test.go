package xlsx

import (
	"bytes"
	"fmt"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

// TestRowsAside: a sheet excelize has read and written in pieces is, to the
// byte, the one it reads and writes itself.
func TestRowsAside(t *testing.T) {
	was := wideRows
	defer func() { wideRows = was }()
	r := grid.Range{R1: 2, C1: 1, R2: 3, C2: 2}
	bold := true
	edits := []struct {
		name string
		do   func(e *Editor, sheet string) error
	}{
		{"style", func(e *Editor, s string) error { _, err := e.Style(s, r, &Look{Bold: &bold}); return err }},
		{"set", func(e *Editor, s string) error {
			return e.Set(s, 9, 5, input.Value{Kind: grid.Text, Text: " a < b "})
		}},
		{"clear", func(e *Editor, s string) error {
			_, err := e.ClearRange(s, r, ClearWhat{Contents: true, Formats: true})
			return err
		}},
		{"columns", func(e *Editor, s string) error { return e.InsertCols(s, 2, 1) }},
		{"rows", func(e *Editor, s string) error { return e.InsertRows(s, 2, 2) }},
	}
	aside := 0
	left := 0
	for path, data := range fixtures(t) {
		if left++; left%raceSlow != 0 {
			continue
		}
		run := func(size, i int) (parts []zipPart, warned []string, said string) {
			wideRows = size
			e, err := openEditorOn(path, data, nil)
			if err != nil {
				return nil, nil, err.Error()
			}
			defer e.Close()
			sheet := e.f.GetSheetList()[0]
			before := rowsAside.Load()
			e.ready(sheet)
			if err := edits[i].do(e, sheet); err != nil {
				return nil, nil, err.Error()
			}
			aside += int(rowsAside.Load() - before)
			if parts, err = writeWorkbook(e.f.beside()); err != nil {
				return nil, nil, err.Error()
			}
			return parts, e.warnings, ""
		}
		for i, ed := range edits {
			whole, w1, said1 := run(1<<40, i)
			pieces, w2, said2 := run(1, i)
			if said1 != said2 || fmt.Sprint(w1) != fmt.Sprint(w2) || len(whole) != len(pieces) {
				t.Errorf("%s, %s: %q %q %d parts, in pieces %q %q %d", path, ed.name, said1, w1, len(whole), said2, w2, len(pieces))
				continue
			}
			for j, p := range whole {
				if q := pieces[j]; p.name != q.name || !bytes.Equal(p.data, q.data) {
					t.Errorf("%s, %s: %s differs in pieces", path, ed.name, p.name)
				}
			}
		}
	}
	if aside*raceSlow < 100 {
		t.Errorf("only %d sheets were read in pieces", aside)
	}
}

// TestRowsOdd: a sheet written in a way excelize sets right is left to it.
func TestRowsOdd(t *testing.T) {
	was := wideRows
	defer func() { wideRows = was }()
	for _, rows := range []string{
		`<row r="1"><c r="A1"><v>1</v></c></row><row r="3" ht="20"><c r="C3" t="str"><v>x</v></c></row>`,
		`<row r="2"><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>2</v></c></row>`,
		`<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>`,
		`<row r="1"><c r="B1"><v>1</v></c><c r="A1"><v>2</v></c></row>`,
		`<row r="1"><c r="A1"><v>1</v></c></row><row r="1"><c r="B1"><v>2</v></c></row>`,
		`<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve"> a </t></is></c><c r="D1" s="0"/></row><row r="4"/><row r="5" hidden="1"></row>`,
		`<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c></row>`,
		``,
	} {
		run := func(size int) string {
			wideRows = size
			f := excelize.NewFile()
			defer f.Close()
			part := "xl/worksheets/sheet1.xml"
			f.Sheet.Delete(part)
			f.Pkg.Store(part, []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1"/><sheetData>`+rows+`</sheetData></worksheet>`))
			loadRows(f, "Sheet1", part)
			if err := f.SetCellValue("Sheet1", "B6", 1.5); err != nil {
				return err.Error()
			}
			list, err := writeWorkbook(f)
			if err != nil {
				return err.Error()
			}
			for _, p := range list {
				if p.name == part {
					return string(p.data)
				}
			}
			return "no sheet"
		}
		whole, pieces := run(1<<40), run(1)
		if whole != pieces || !strings.Contains(whole, "1.5") {
			t.Errorf("%s\nwhole:  %s\npieces: %s", rows, whole, pieces)
		}
	}
}

// The sheet an array spills over is read in pieces before its cells are written, as it was
// for the formula: working out the results had excelize let go of it. What is written is
// the same as without.
func TestSpillReadsAside(t *testing.T) {
	was := wideRows
	defer func() { wideRows = was }()
	data := fixtures(t)["testdata/tables.xlsx"]
	run := func(size int) (parts []zipPart, aside int64) {
		wideRows = size
		e, err := openEditorOn("tables.xlsx", data, nil)
		if err != nil {
			t.Fatal(err)
		}
		defer e.Close()
		sheet := e.f.GetSheetList()[0]
		e.ready(sheet)
		if err := e.Set(sheet, 20, 9, input.Value{Kind: grid.Text, Formula: "SEQUENCE(5,2)"}); err != nil {
			t.Fatal(err)
		}
		before := rowsAside.Load()
		if parts, _, err = e.written(); err != nil {
			t.Fatal(err)
		}
		return parts, rowsAside.Load() - before
	}
	whole, none := run(1 << 40)
	pieces, some := run(1)
	if none != 0 || some == 0 {
		t.Errorf("read in pieces %d times, and %d where no sheet is large enough", some, none)
	}
	if len(whole) != len(pieces) {
		t.Fatalf("%d parts, in pieces %d", len(whole), len(pieces))
	}
	for i, p := range whole {
		if q := pieces[i]; p.name != q.name || !bytes.Equal(p.data, q.data) {
			t.Errorf("%s differs in pieces", p.name)
		}
	}
	if !bytes.Contains(whole[slices.IndexFunc(whole, func(p zipPart) bool { return strings.HasSuffix(p.name, "sheet1.xml") })].data, []byte(`ref="I20:J24"`)) {
		t.Error("the array is not laid out")
	}
}

func TestPatchEmptiesLastRow(t *testing.T) {
	const first = `<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>`
	const end = `</sheetData></worksheet>`
	p := rowPatch{row: 2, had: []grid.Cell{{Kind: grid.Number, Num: 2}},
		was: lineLook{style: -1, cells: []int32{0}}, now: lineLook{style: -1}}
	for _, attrs := range []string{"", ` hidden="1"`} {
		row := `<row r="2"` + attrs + `>`
		before := []byte(first + row + `<c r="A2"><v>2</v></c></row>` + end)
		want := first + end
		if attrs != "" {
			want = first + row + "</row>" + end
		}
		got, ok := aroundRows(before, before, []rowPatch{p}, grid.Range{}, 1)
		if !ok || string(got) != want {
			t.Errorf("after removing A2: %s, want %s", got, want)
		}
	}
}
