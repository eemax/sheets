package engine

import (
	"errors"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
)

// References into other workbooks: [1]BA!$AE$10, '[1]May 2021'!$A$2:$A$29.
// The number is the workbook's place among those this one links to. Such a
// workbook is closed as far as sheets can tell, and Excel then answers from
// the values it kept of it when it last read it, which are in this file,
// until someone updates the links:
//
//	[1]BA!$AE$10                         the value kept of that cell
//	VLOOKUP(C2,[1]Lookup!A:B,2,FALSE)    looked up among the values kept
//
// A cell the file keeps nothing of is unknown, not blank: Excel writes the
// cells that hold something of the ranges its formulas read, but a formula
// another tool wrote may read cells Excel never fetched.
//
// A table is found through its workbook, so a reference into a table of a
// closed one ([1]!Sales[Units], [1]!Sales[[#This Row],[Date]]) is #REF! as
// soon as Excel recalculates it, and functions take it as that error.

// ExternalBook is a Book that keeps values of the workbooks its formulas
// link to. book counts from 1, as [1] does.
type ExternalBook interface {
	// ExternalCell gives the value kept of a cell; kept is false when there
	// is none.
	ExternalCell(book int, sheet string, row, col int) (v Value, kept bool)
	// ExternalExtent bounds the cells kept of a sheet; ok is false when the
	// linked workbook is not known, or has no such sheet.
	ExternalExtent(book int, sheet string) (rows, cols int, ok bool)
}

// A sheet of another workbook goes by "[1]Name" in nodes and references:
// no sheet of this workbook can have such a name.

func isExternal(sheet string) bool {
	_, _, ok := splitExternal(sheet)
	return ok
}

// splitExternal reads "[1]Name". [0] is this workbook itself.
func splitExternal(sheet string) (book int, name string, ok bool) {
	if !strings.HasPrefix(sheet, "[") {
		return 0, "", false
	}
	n, name, ok := strings.Cut(sheet[1:], "]")
	if !ok || name == "" || strings.Trim(n, "0123456789") != "" {
		return 0, "", false
	}
	book, err := strconv.Atoi(n)
	return book, name, err == nil && book > 0
}

// externalAt reads the reference at the start of s, which begins with a
// bracket: [1]Sheet!A1, or [1]!Table[Column], which is #REF!.
func externalAt(s string) (token, int, error) {
	end := strings.IndexByte(s, ']')
	if end < 0 {
		return token{}, 0, ErrSyntax
	}
	i := end + 1
	word := func() {
		for i < len(s) {
			r, size := utf8.DecodeRuneInString(s[i:])
			if !(unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_' || r == '.' || r == '\\' || r == '?') {
				return
			}
			i += size
		}
	}
	word()
	if i >= len(s) || s[i] != '!' {
		return token{}, 0, errStructured // [Units]: a column of the table around the formula
	}
	if n := s[1:end]; n == "0" || n == "" || strings.Trim(n, "0123456789") != "" {
		return token{}, 0, errExternal
	}
	if i > end+1 {
		t, n, err := refAfterSheet(s[:i], s[i+1:])
		return t, i + 1 + n, err
	}
	// [1]!Name or [1]!Table[Column].
	i++
	start := i
	word()
	if i == start || i >= len(s) || s[i] != '[' {
		return token{}, 0, errExternalName
	}
	depth := 0
	for ; i < len(s); i++ {
		switch s[i] {
		case '\'': // escapes the next character of a column's name
			i++
		case '[':
			depth++
		case ']':
			if depth--; depth == 0 {
				return token{kind: tErr, text: ErrRef}, i + 1, nil
			}
		}
	}
	return token{}, 0, ErrSyntax
}

var errExternalName = errors.New("uses a name of another workbook")

// parseOwn parses a formula for reading what it refers to in this workbook:
// one that refers to another cannot be read so.
func parseOwn(text string) (*node, error) {
	n, err := Parse(text)
	if err == nil && strings.Contains(text, "[") && linksOut(n) {
		return nil, errExternal
	}
	return n, err
}

func linksOut(n *node) bool {
	if n.kind == nRef && isExternal(n.sheet) {
		return true
	}
	for _, a := range n.args {
		if linksOut(a) {
			return true
		}
	}
	return false
}

// externalSheet bounds what is kept of a sheet of another workbook, or says
// why there is nothing.
func (e *Engine) externalSheet(sheet string) (rows, cols int, why string) {
	n, name, _ := splitExternal(sheet)
	eb, ok := e.book.(ExternalBook)
	if !ok {
		return 0, 0, errExternal.Error()
	}
	rows, cols, ok = eb.ExternalExtent(n, name)
	if !ok {
		return 0, 0, "it reads " + name + " in another workbook, of which the file keeps nothing"
	}
	return rows, cols, ""
}

// extent is Book.Extent, for the sheets of other workbooks too. Whole
// columns of one end a row past the last value kept: what lies there is
// not known, so a formula that reads on to it is not either.
func (e *Engine) extent(sheet string) (rows, cols int, ok bool) {
	if !isExternal(sheet) {
		x, known := e.kept.extents[sheet]
		if !known {
			if x.rows, x.cols, x.ok = e.book.Extent(sheet); e.kept.extents == nil {
				e.kept.extents = map[string]extentOf{}
			}
			e.kept.extents[sheet] = x
		}
		return x.rows, x.cols, x.ok
	}
	rows, cols, why := e.externalSheet(sheet)
	return min(rows+1, maxRows), min(cols+1, grid.MaxCols), why == ""
}

func (e *Engine) externalCell(sheet string, row, col int) Value {
	n, name, _ := splitExternal(sheet)
	if eb, ok := e.book.(ExternalBook); ok {
		if v, kept := eb.ExternalCell(n, name, row, col); kept {
			return v
		}
	}
	return unsupported("it reads cells of " + name + " in another workbook that the file keeps no values of")
}

func externalRef(v Value) bool { return v.Kind == Ref && isExternal(v.Ref.Sheet) }

// own passes on a value the reference operators (A1:B2, a space, a union)
// can take: cells of a closed workbook are values to Excel, not places to
// span from.
func (c *ctx) own(v Value) Value {
	if externalRef(v) {
		return c.fail(unsupported("it joins references into another workbook"))
	}
	return v
}

// needsCells are the functions that take a range of an open workbook only,
// not an array of values. With the workbook closed Excel gives an error for
// them (#VALUE! for COUNTIF) once it recalculates, though it shows the
// result it stored until then.
var needsCells = func() map[string]bool {
	m := map[string]bool{}
	for _, f := range strings.Fields(`SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS MAXIFS MINIFS COUNTBLANK
		RANK RANK.EQ RANK.AVG SUBTOTAL AGGREGATE OFFSET ROW COLUMN ISREF ISFORMULA FORMULATEXT AREAS CELL SHEET SHEETS`) {
		m[f] = true
	}
	return m
}()

// externalCall answers a call that is given cells of another workbook,
// where that differs from any other call (done).
func (c *ctx) externalCall(name string, a []Value, lift bool) (v Value, done bool) {
	any := false
	for _, x := range a {
		any = any || externalRef(x)
	}
	if !any {
		return Value{}, false
	}
	if needsCells[name] {
		return c.fail(unsupported(name + " is given cells of another workbook, which Excel reads only while that workbook is open")), true
	}
	if lift {
		return Value{}, false
	}
	return c.lookupKept(name, a)
}

// lookupKept answers a lookup of an exact match in cells of another
// workbook, going down them to the first match as Excel does: the cells
// after it do not matter, kept or not. (Read as any array is, a list with
// one cell not kept would leave every lookup in it unknown.)
//
//	MATCH(A3,'[1]May 2021'!$A$2:$A$29,0)
//	VLOOKUP(C2,[1]Lookup!A:B,2,FALSE)
//
// done is false for what the function itself answers.
func (c *ctx) lookupKept(name string, a []Value) (v Value, done bool) {
	if len(a) < 2 || !externalRef(a[1]) || a[0].Kind == Error || len(a[1].Ref.Areas) != 1 {
		return Value{}, false
	}
	x, area := a[0], c.bounded(a[1].Ref.Sheet, a[1].Ref.Areas[0])
	if area.Rows() < 1 || area.Cols() < 1 {
		return Value{}, false
	}
	is := func(i int, want float64) bool {
		if isMissing(a[i]) {
			return want == 0
		}
		n, err := toNumber(a[i])
		return err == nil && n == want
	}
	keys, wild, index := area, true, 0
	switch name {
	case "MATCH":
		if len(a) != 3 || !is(2, 0) || area.Rows() > 1 && area.Cols() > 1 {
			return Value{}, false
		}
	case "XMATCH", "XLOOKUP":
		wild = false
		for i, first := range map[string][2]int{"XMATCH": {2, 3}, "XLOOKUP": {4, 5}}[name] {
			// Exact match, first to last: both what is meant when left out.
			if first < len(a) && !isMissing(a[first]) && !is(first, float64(i)) {
				return Value{}, false
			}
		}
		if area.Rows() > 1 && area.Cols() > 1 {
			return Value{}, false
		}
	case "VLOOKUP", "HLOOKUP":
		if len(a) != 4 || !is(3, 0) {
			return Value{}, false
		}
		n, err := toNumber(a[2])
		if err != nil || n < 1 {
			return Value{}, false
		}
		index = int(n) - 1
		whole := a[1].Ref.Areas[0]
		if name == "VLOOKUP" {
			keys.C2 = keys.C1
			if index >= whole.Cols() {
				return errv(ErrRef), true
			}
		} else {
			keys.R2 = keys.R1
			if index >= whole.Rows() {
				return errv(ErrRef), true
			}
		}
	default:
		return Value{}, false
	}
	sheet := a[1].Ref.Sheet
	for i := 0; i < keys.Rows()*keys.Cols(); i++ {
		r, col := keys.R1+i, keys.C1
		if keys.Cols() > 1 {
			r, col = keys.R1, keys.C1+i
		}
		k := c.cell(sheet, r, col)
		if k.Kind == Error && k.Str == ErrUnsupported {
			return k, true
		}
		if !lookupEq(x, k, wild) {
			continue
		}
		switch name {
		case "MATCH", "XMATCH":
			return num(float64(i + 1)), true
		case "VLOOKUP":
			return c.cell(sheet, r, col+index), true
		case "HLOOKUP":
			return c.cell(sheet, r+index, col), true
		}
		// XLOOKUP: that element of the array to return from.
		if a[2].Kind != Ref || len(a[2].Ref.Areas) != 1 {
			return Value{}, false
		}
		from := a[2].Ref.Areas[0]
		if keys.Cols() > 1 {
			if from.Cols() != a[1].Ref.Areas[0].Cols() {
				return Value{}, false
			}
			from.C1 += i
			from.C2 = from.C1
		} else {
			if from.Rows() != a[1].Ref.Areas[0].Rows() {
				return Value{}, false
			}
			from.R1 += i
			from.R2 = from.R1
		}
		return Value{Kind: Ref, Ref: &RefV{Sheet: a[2].Ref.Sheet, Areas: []Area{from}}}, true
	}
	return Value{}, false
}
