package xlsx

import (
	"fmt"
	"math"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// What a workbook looks like is the same read beside its cells, in pieces, as
// read by itself; so are its rules, and the styles an edit starts from.
func TestSightBesideCells(t *testing.T) {
	was := rowsPiece
	defer func() { rowsPiece = was }()
	all := grid.Range{R1: 1, C1: 1, R2: grid.MaxRows, C2: grid.MaxCols}
	n := 0
	for name, data := range fixtures(t) {
		rowsPiece = 1 << 30
		whole, err1 := Sights(data)
		_, lays, _, err := parse(data)
		if err != nil {
			continue
		}
		rowsPiece = 1500
		if len(data) > 100<<10 {
			rowsPiece = 50000
		}
		st := NewState(data)
		got, err2 := st.Sight()
		if fmt.Sprint(err1) != fmt.Sprint(err2) {
			t.Fatalf("%s: %v, and beside its cells %v", name, err1, err2)
		}
		if err1 != nil {
			continue
		}
		if !reflect.DeepEqual(got.looks, whole.looks) || len(got.Sheets) != len(whole.Sheets) {
			t.Fatalf("%s: other looks", name)
		}
		for i := range whole.Sheets {
			a, b := whole.Sheets[i], got.Sheets[i]
			ran := func(st *Styles) (out [][5]int) {
				st.Each(all, func(row, from, to, style int, empty bool) {
					e := 0
					if empty {
						e = 1
					}
					out = append(out, [5]int{row, from, to, style, e})
				})
				for _, r := range st.rows {
					out = append(out, [5]int{int(r.row), 0, 0, int(r.style)})
				}
				return out
			}
			if x, y := ran(a.cells), ran(b.cells); !reflect.DeepEqual(x, y) {
				t.Errorf("%s: %s: other formats", name, a.Name)
			}
			a.cells, b.cells = nil, nil
			if x, y := fmt.Sprintf("%+v", a), fmt.Sprintf("%+v", b); x != y {
				t.Errorf("%s: %s is\n%s\nbeside its cells\n%s", name, a.Name, x, y)
			}
			x, _ := SheetRules(data, a.Name)
			y, _ := st.Rules(a.Name)
			if !reflect.DeepEqual(x, y) {
				t.Errorf("%s: %s: other rules", name, a.Name)
			}
			n++
		}
		for sheet, l := range st.layouts() {
			w := *lays[sheet]
			w.looks, w.sight = nil, nil
			l.cells, l.runs = l.styledCells(), nil
			if len(w.cells) == 0 && len(l.cells) == 0 {
				w.cells, l.cells = nil, nil
			}
			if x, y := fmt.Sprintf("%+v", w), fmt.Sprintf("%+v", *l); x != y {
				t.Errorf("%s: the layout of %s is\n%.600s\nbeside its looks\n%.600s", name, sheet, x, y)
			}
		}
	}
	if n < 200 {
		t.Errorf("only %d sheets", n)
	}
}

// Rows that break off, and a part that is no XML, are an error wherever a piece ends,
// and never a panic: the goroutine that reads them has nobody to catch it.
func TestBrokenRowsInPieces(t *testing.T) {
	was := rowsPiece
	defer func() { rowsPiece = was }()
	read := func(part string, piece int) (err error) {
		defer func() {
			if p := recover(); p != nil {
				err = fmt.Errorf("%.60q in pieces of %d: panic: %v", part, piece, p)
				t.Error(err)
			}
		}()
		rowsPiece = piece
		lay := &layout{spills: map[[2]int]grid.Range{}, looks: &sheetLooks{}, sight: &sightPart{}}
		p := &pkg{now: map[string][]byte{"s.xml": []byte(part)}}
		_, err = p.worksheet("s.xml", math.MaxInt, grid.NewSheet("S"), lay, nil, []uint16{0, 1}, nil, nil, nil)
		return err
	}
	const start = `<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>`
	for _, broken := range []string{`<row <row `, `<row r="2"`, `<row r="2"><c `, `<row r="2"><c r="A2"><f t="shared"`, `<row r="2"><c><f t="shared" si="0">A1</f>`, `<row r="2"><f>shared`, `<?>`, `<`, `</`, `<!`} {
		part := start + broken
		for pad := range 24 { // the piece ends at, before and after each
			read(strings.Repeat(" ", pad)+part+strings.Repeat(" ", 600), len(part)+12)
		}
		read(part, len(part))
		read(broken+start, len(start))
	}
	for _, none := range []string{"sheetData", "sheetData>", ">", "<sheetData", ""} {
		read(none, 1000)
		read(none, 1)
	}
}
