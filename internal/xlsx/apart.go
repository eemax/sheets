package xlsx

import (
	"encoding/json"
	"sort"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// Where a cell typed or appended below a plain range departs, on purpose,
// from what Excel does as a person types there (docs/excel-findings.md, "Typed below a plain range").
// The change report names each: none is silent.

// An Apart is one such cell.
type Apart struct {
	Sheet    string
	Row, Col int
	Kind     ApartKind
	// Note is the formula Excel would have filled in (ApartEmpty), or the
	// format of the cell a formula reads (ApartReads).
	Note string
}

// ApartKind is how a cell departs.
type ApartKind string

const (
	ApartBorders ApartKind = "borders"       // took borders of the rows above that typing does not give
	ApartFew     ApartKind = "few rows"      // took a look fewer rows share than Excel asks for
	ApartCode    ApartKind = "number format" // took the format of rows whose looks differ
	ApartFormula ApartKind = "formula look"  // a formula that took more than a number format
	ApartReads   ApartKind = "formula reads" // a formula in its column's format, not that of the cell it reads
	ApartEmpty   ApartKind = "not filled"    // left empty where Excel fills a formula down
)

// bare tells whether a format says nothing but its number format and
// borders.
func (x *xfs) bare(id int) bool {
	rest := func(id int) string { return strings.TrimPrefix(x.faceKey(id), x.code(id)+"|") }
	return id == 0 || !x.ok(id) || rest(id) == rest(0)
}

// lined tells whether a format has a border left or right, and at its top
// or bottom.
func (x *xfs) lined(id int) (sides, ends bool) {
	if !x.ok(id) || x.f.Styles.Borders == nil {
		return false, false
	}
	n := x.f.Styles.CellXfs.Xf[id].BorderID
	if n == nil || *n >= len(x.f.Styles.Borders.Border) {
		return false, false
	}
	b := x.f.Styles.Borders.Border[*n]
	return b.Left != nil && b.Left.Style != "" || b.Right != nil && b.Right.Style != "",
		b.Top != nil && b.Top.Style != "" || b.Bottom != nil && b.Bottom.Style != ""
}

// sides is what the left and right borders of a format say.
func (x *xfs) sides(id int) string {
	if sides, _ := x.lined(id); !sides {
		return ""
	}
	b := x.f.Styles.Borders.Border[*x.f.Styles.CellXfs.Xf[id].BorderID]
	left, _ := json.Marshal(b.Left)
	right, _ := json.Marshal(b.Right)
	return string(left) + string(right)
}

// reads is the number format of the first cell a formula of sheet reads
// there, when that is another than code: Excel gives a formula typed that
// one. "" when it is the same, or not known (General was not asked).
func reads(f, sheet, code string, wb *grid.Workbook, at func(row, col int) (*grid.Cell, bool)) string {
	for _, u := range formula.RefUses(f) {
		if u.Sheet != "" && !strings.EqualFold(u.Sheet, sheet) {
			return ""
		}
		c, ok := at(u.Range.R1, u.Range.C1)
		if !ok || c.IsEmpty() {
			return ""
		}
		if fm := wb.FormatOf(c); fm.Kind != grid.General && fm.Code != "" && fm.Code != code {
			return fm.Code
		}
		return ""
	}
	return ""
}

// notFilled are the cells right below a column of formulas that Excel fills
// down as a value they read is typed: with five rows alike above (measured;
// three do not do, four was not asked). sheets leaves them empty.
func notFilled(h tableHost, sheet string) []Apart {
	typed := h.typedIn(sheet)
	first := map[int]int{} // the first row typed, by column
	for _, p := range typed {
		if r, ok := first[p[1]]; !ok || p[0] < r {
			first[p[1]] = p[0]
		}
	}
	value := func(row, col int) bool {
		v, ok := h.typedNow(sheet, row, col)
		return ok && v.Formula == "" && !v.IsEmpty()
	}
	tables := h.tablesOf(sheet)
	seen := map[[2]int]bool{}
	var out []Apart
	below := func(row, col, fc int) {
		var key, shown string
		for r := row - 1; r >= row-inheritRows; r-- {
			f := h.formulaNow(sheet, r, fc)
			if _, mine := h.typedNow(sheet, r, fc); f == "" || mine {
				return
			}
			k, d := formula.Pattern(f, r, fc)
			if key == "" {
				key, shown = k, d
			}
			if k != key {
				return
			}
		}
		read := false
		for _, u := range formula.RefUses(formula.Shift(h.formulaNow(sheet, row-1, fc), 1, 0)) {
			read = read || (u.Sheet == "" || strings.EqualFold(u.Sheet, sheet)) && u.Range.Contains(row, col)
		}
		for r := row; read && value(r, col) && !h.contentNow(sheet, r, fc); r++ {
			if !seen[[2]int{r, fc}] {
				seen[[2]int{r, fc}] = true
				out = append(out, Apart{Sheet: sheet, Row: r, Col: fc, Kind: ApartEmpty, Note: "=" + shown})
			}
		}
	}
	for col, row := range first {
		if row <= inheritRows || !value(row, col) || !h.contentNow(sheet, row-1, col) {
			continue
		}
		inTable := false
		for _, t := range tables {
			inTable = inTable || t.ref.Contains(row-1, col)
		}
		if inTable {
			continue
		}
		for _, step := range []int{-1, 1} {
			for fc := col + step; fc >= 1 && fc <= grid.MaxCols && h.contentNow(sheet, row-1, fc); fc += step {
				below(row, col, fc)
			}
		}
	}
	sort.Slice(out, func(i, j int) bool {
		if out[i].Col != out[j].Col {
			return out[i].Col < out[j].Col
		}
		return out[i].Row < out[j].Row
	})
	return out
}

func (e *Editor) typedIn(sheet string) [][2]int {
	var out [][2]int
	for k := range e.typed {
		if strings.EqualFold(k.sheet, sheet) {
			out = append(out, [2]int{k.row, k.col})
		}
	}
	return out
}

func (s *StreamEditor) typedIn(sheet string) [][2]int {
	var out [][2]int
	for pos, c := range s.edits[strings.ToLower(sheet)] {
		if c.fresh {
			out = append(out, pos)
		}
	}
	return out
}

// lookApart is what the report says of a cell that took look below a plain
// range: beyond is what inheritLook said of it.
func (x *xfs) lookApart(sheet string, row, col, look int, beyond ApartKind, f string, wb *grid.Workbook, at func(row, col int) (*grid.Cell, bool)) (Apart, bool) {
	a := Apart{Sheet: sheet, Row: row, Col: col, Kind: beyond}
	if beyond == "" && f != "" && look > 0 {
		if a.Note = reads(f, sheet, x.code(look), wb, at); a.Note != "" {
			a.Kind = ApartReads
		}
	}
	return a, a.Kind != ""
}
