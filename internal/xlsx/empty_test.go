package xlsx

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/xuri/excelize/v2"
)

func TestSameSave(t *testing.T) {
	if SameSave("s.csv", nil, []byte{}) || !SameSave("s.csv", []byte{}, []byte{}) ||
		SameSave("s.csv", []byte("1\r\n"), []byte("1\n")) {
		t.Fatal("CSV creation or a different line ending is a real write")
	}
	f := excelize.NewFile()
	defer f.Close()
	if err := f.SetCellStr("Sheet1", "A1", "blue"); err != nil {
		t.Fatal(err)
	}
	buf, err := f.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	book := buf.Bytes()
	patch := func(data []byte, part, old, new string) []byte {
		t.Helper()
		found := false
		b := patchZip(t, data, part, func(s string) string {
			found = strings.Contains(s, old)
			return strings.Replace(s, old, new, 1)
		})
		if !found {
			t.Fatalf("%s: missing %s", part, old)
		}
		return b
	}
	const shared = ` t="s"><v>0</v>`
	const sst = "xl/sharedStrings.xml"
	inline := patch(book, dataPart, shared, ` t="inlineStr"><is><t>blue</t></is>`)
	if !SameSave("s.xlsx", book, inline) {
		t.Fatal("same plain text")
	}
	for _, changed := range [][]byte{
		patch(inline, dataPart, "blue", "Blue"),
		patch(inline, dataPart, "<t>", `<t xml:space="preserve">`),
		patch(book, dataPart, shared, ` t="str"><f>"blue"</f><v>blue</v>`),
		patch(book, sst, "blue", "Blue"),
		patch(book, "xl/workbook.xml", "Sheet1", "SHEET1"),
	} {
		if SameSave("s.xlsx", book, changed) {
			t.Error("a different text, format, formula or sheet name would be lost")
		}
	}
	rich := patch(book, sst, "<t>blue</t>", "<r><rPr><b/></rPr><t>blue</t></r>")
	if SameSave("s.xlsx", rich, patch(rich, dataPart, shared, ` t="inlineStr"><is><t>blue</t></is>`)) {
		t.Fatal("loss of rich text")
	}
	extra := func(b []byte) []byte {
		return patch(b, sst, "</sst>", "<si><t>extra</t></si></sst>")
	}
	bad := patch(book, dataPart, shared, ` t="s"><v>1</v>`)
	if SameSave("s.xlsx", bad, extra(bad)) || !SameSave("s.xlsx", book, extra(book)) {
		t.Fatal("an appended text matters if any cell uses its index")
	}
}

func TestStyledDateEntry(t *testing.T) {
	s := grid.NewSheet("Days")
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s}, Date1904: true, Formats: []grid.Format{{}, grid.ClassifyFormat("yyyy-mm-dd")}}
	ed := &Editor{wb: wb, layouts: map[string]*layout{s.Name: {styled: true}}}
	var check EntryCheck
	v := input.Parse("2025-01-01", false)
	// The same day, then the same digits in a different date system.
	s.Set(1, 1, grid.Cell{Kind: grid.Number, Fmt: 1, Num: v.Num - 1462})
	s.Set(2, 1, grid.Cell{Kind: grid.Number, Fmt: 1, Num: v.Num})
	if !check.Same(ed, s.Name, 1, 1, v) || check.Same(ed, s.Name, 2, 1, v) {
		t.Fatal("a date must agree in the workbook's date system")
	}
}
