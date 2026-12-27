package xlsx

import (
	"fmt"
	"math"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// fixtures are the workbooks of the repository's tests.
func fixtures(t *testing.T) map[string][]byte {
	out := map[string][]byte{}
	for _, dir := range []string{"testdata/*.xlsx", "testdata/*/*.xlsx", "../fuzz/testdata/*/*.xlsx", "../cli/testdata/excel-edits/books/*.xlsx"} {
		list, _ := filepath.Glob(dir)
		for _, f := range list {
			b, err := os.ReadFile(f)
			if err != nil {
				t.Fatal(err)
			}
			out[f] = b
		}
	}
	if len(out) < 100 {
		t.Fatalf("only %d workbooks", len(out))
	}
	return out
}

// A sheet read in pieces reads as it does in one go, wherever it is cut.
func TestReadInPieces(t *testing.T) {
	was := rowsPiece
	defer func() { rowsPiece = was }()
	cut := 0
	for name, data := range fixtures(t) {
		rowsPiece = 1 << 30
		whole, lays, _, err1 := parse(data)
		sizes := []int{600, 1500, 5000}
		if len(data) > 100<<10 {
			sizes = []int{50000}
		}
		for _, rowsPiece = range sizes {
			got, gotLays, _, err2 := parse(data)
			if fmt.Sprint(err1) != fmt.Sprint(err2) {
				t.Fatalf("%s: %v, in pieces %v", name, err1, err2)
			}
			if err1 != nil {
				continue
			}
			if !reflect.DeepEqual(bookRead(got), bookRead(whole)) {
				t.Errorf("%s: other cells in pieces of %d", name, rowsPiece)
			}
			if !reflect.DeepEqual(gotLays, lays) {
				t.Errorf("%s: other layouts in pieces of %d", name, rowsPiece)
			}
			cut++
		}
	}
	if cut < 300 {
		t.Errorf("only %d read", cut)
	}
}

func bookRead(wb *grid.Workbook) *grid.Workbook {
	c := *wb
	c.Resolver = nil
	return &c
}

// The cut is just before the last row. An unfinished sheet at a cut
// is normal; a repeated row straddling the cut is not, even if empty.
func TestDamageAcrossPieces(t *testing.T) {
	const head = `<worksheet><sheetData><row r="2"/>`
	const row = `<row r="3"><c r="B3"><v>1</v></c></row>`
	const tail = `</sheetData></worksheet>`
	gap := strings.Repeat(" ", 500)
	for _, tc := range []struct {
		part string
		bad  bool
	}{
		{head + row + gap + tail, false},
		{head + `<row r="2"/>` + gap + tail, true},
		{head + row + gap, true},
		{head + row + gap + "</sheetData>", true},
		{head + row + gap + `</sheetData><row r="4"/></worksheet>`, true},
		{head + row + gap + tail + "<worksheet><sheetData/></worksheet>", true},
		{head + row + gap + "</sheetData><x></y></worksheet>", true},
		{head + `<row r="3"><c r="C3"/><c r="C3"/></row>` + gap + tail, true},
		{head + `<row r="3"><c r="C4"/></row>` + gap + tail, true},
		{head + `<row r="3"><c><v>1</v><v>2</v></c></row>` + gap + tail, true},
		{head + `<row r="3"><c><v>1</v></c></row>` + gap + "<!--end-->" + tail, false},
		{head + `<row r="3"><c><x:v>1</y:v></c></row>` + gap + "<!--end-->" + tail, true},
		{`<x:worksheet><sheetData>` + row + gap + "</sheetData></x:worksheet>", false},
		{`<worksheet><sheetData/></worksheet>`, false},
	} {
		for _, size := range []int{512, 1024} {
			p := &pkg{now: map[string][]byte{"s.xml": []byte(tc.part)}}
			lay := &layout{}
			back := Pieces(size, nil)
			_, err := p.worksheet("s.xml", math.MaxInt, grid.NewSheet("S"), lay, nil, nil, nil, nil, nil)
			back()
			if err != nil || lay.torn != tc.bad {
				t.Errorf("%.100s in %d bytes: torn=%v, err=%v; want torn=%v", tc.part, size, lay.torn, err, tc.bad)
			}
		}
	}
}

// What a piece cannot know by itself: a filled-down formula begun rows before,
// rows without a number or out of order, a comment, a broken tag.
func TestReadPiecesUneven(t *testing.T) {
	was := rowsPiece
	defer func() { rowsPiece = was }()
	rows := func(n int, fn func(i int) string) string {
		var b strings.Builder
		for i := 1; i <= n; i++ {
			b.WriteString(fn(i))
		}
		return b.String()
	}
	for what, body := range map[string]string{
		"shared": rows(60, func(i int) string {
			f := `<f t="shared" si="0"/>`
			if i%20 == 1 { // the same number begun again
				f = fmt.Sprintf(`<f t="shared" ref="B%d:B%d" si="0">A%d*%d</f>`, i, i+19, i, i)
			}
			return fmt.Sprintf(`<row r="%d"><c r="A%d"><v>%d</v></c><c r="B%d">%s<v>1</v></c><c r="C%d" t="inlineStr"><is><t>a shared &lt;f</t></is></c></row>`, i, i, i, i, f, i)
		}),
		"no numbers": rows(60, func(i int) string { return `<row><c><v>1</v></c><c><f>A1</f></c></row>` }),
		"out of order": rows(60, func(i int) string {
			return fmt.Sprintf(`<row r="%d"><c r="A%d"><v>%d</v></c></row>`, 61-i, 61-i, i)
		}),
		"twice": rows(60, func(i int) string {
			return fmt.Sprintf(`<row r="%d"><c r="A%d" s="1"><v>%d</v></c></row>`, (i+1)/2, (i+1)/2, i)
		}),
		"comment": rows(60, func(i int) string {
			return fmt.Sprintf(`<row r="%d"><c r="A%d"><v>%d</v></c></row><!-- <row r="9"><c r="A9"><v>5</v></c></row> -->`, i, i, i)
		}),
		"broken": rows(60, func(i int) string {
			if i == 40 {
				return `<row r="40"><c r="A40"><v>4</v</c></row>`
			}
			return fmt.Sprintf(`<row r="%d" hidden="1" outlineLevel="1"><c r="A%d"><v>%d</v></c></row>`, i, i, i)
		}),
		"grouped": rows(60, func(i int) string {
			return fmt.Sprintf(`<row r="%d" hidden="%d" outlineLevel="%d"><c r="A%d" s="1"><f t="array" ref="A%d">1</f></c></row>`, i, i%7/3, i%9/4, i, i)
		}),
	} {
		part := `<?xml version="1.0"?><worksheet><sheetPr filterMode="1"/><cols><col min="1" max="3" style="1"/></cols><sheetData>` + body +
			`</sheetData><autoFilter ref="A1:B9"/><mergeCells><mergeCell ref="E1:F1"/></mergeCells><conditionalFormatting/></worksheet>`
		read := func(n int) string {
			rowsPiece = n
			sh, lay := grid.NewSheet("S"), &layout{spills: map[[2]int]grid.Range{}}
			p := &pkg{now: map[string][]byte{"s.xml": []byte(part)}}
			pending, err := p.worksheet("s.xml", math.MaxInt, sh, lay, nil, []uint16{0, 1}, nil, nil, nil)
			if err != nil {
				return fmt.Sprint(err)
			}
			said := fmt.Sprintf("%+v %+v %v", *sh, *lay, pending)
			return regexp.MustCompile(`finds:0x[0-9a-f]+`).ReplaceAllString(said, "") // where it is in memory
		}
		whole := read(1 << 30)
		for _, n := range []int{200, 400, 900, 2000} {
			if got := read(n); got != whole {
				t.Errorf("%s, in pieces of %d:\n%.900s\nwhole:\n%.900s", what, n, got, whole)
			}
		}
	}
}

// The styles a held workbook's cells are read with are those its parts have.
func TestLooksRead(t *testing.T) {
	was := rowsPiece
	defer func() { rowsPiece = was }()
	rowsPiece = 1500
	read := 0
	for name, data := range fixtures(t) {
		if strings.Contains(name, "/refuse/") {
			continue // rows out of order, and the like
		}
		st := NewState(data)
		wb, err := st.Grid()
		if err != nil {
			continue
		}
		s := newStream("")
		if err := s.openZip(data); err != nil {
			t.Fatal(name, err)
		}
		if s.prefixed() {
			continue
		}
		for n, l := range st.lays {
			read++
			if l.looks == nil {
				t.Errorf("%s, %s: no styles", name, n)
			}
		}
		one, two := &facts{p: s.p, parts: s.parts}, &facts{p: s.p, parts: s.parts}
		if err := one.readStyles(wb, st.lays); err != nil {
			t.Fatal(name, err)
		}
		if err := two.readStyles(wb, nil); err != nil {
			t.Fatal(name, err)
		}
		for n, a := range one.looks {
			b := two.looks[n]
			if !reflect.DeepEqual(a.cols, b.cols) || len(a.rows) != len(b.rows) {
				t.Errorf("%s, %s: %d rows, columns %v; its part has %d, %v", name, n, len(a.rows), a.cols, len(b.rows), b.cols)
				continue
			}
			for i := range a.rows {
				x, y := fmt.Sprintf("%+v", a.rows[i]), fmt.Sprintf("%+v", b.rows[i])
				if x != y {
					t.Errorf("%s, %s, row %d: %s, its part has %s", name, n, i+1, x, y)
				}
			}
		}
	}
	if read < 100 {
		t.Errorf("only %d sheets", read)
	}
}

// A sheet that cannot be cut, and is too large to hold, is read as it comes: the same
// cells, and its looks when they are asked for.
func TestReadUncut(t *testing.T) {
	data, err := os.ReadFile("testdata/choir.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	pad := strings.Repeat(`<x a="  "/>`, 150_000)
	for what, edit := range map[string]func(string) string{
		"one row":     func(s string) string { return strings.Replace(s, `<c r="A1"`, pad+`<c r="A1"`, 1) },
		"and comment": func(s string) string { return strings.Replace(s, `<c r="A1"`, "<!-- x -->"+pad+`<c r="A1"`, 1) },
	} {
		long := patchZip(t, data, "xl/worksheets/sheet1.xml", edit)
		var said [2]string
		for i, most := range []int{restMost, 1000} {
			was := restMost
			restMost = most
			st := NewState(long)
			wb, err := st.Grid()
			if err != nil {
				t.Fatal(err)
			}
			if held := st.lays[wb.Sheets[0].Name].sight != nil; held != (i == 0) {
				t.Errorf("%s: its looks are held: %v", what, held)
			}
			wb.Sheets[0].Each(wb.Sheets[0].Used(), func(r, c int, x *grid.Cell) { said[i] += fmt.Sprintf("%d %d %+v\n", r, c, *x) })
			sight, err := st.Sight()
			if err != nil {
				t.Fatal(err)
			}
			said[i] += fmt.Sprintf("%+v", sight.Sheets[0].Rows)
			restMost = was
		}
		if said[0] != said[1] {
			t.Errorf("%s: read as it comes\n%s\nand not\n%s", what, said[1], said[0])
		}
	}
}
