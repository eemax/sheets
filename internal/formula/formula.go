// Package formula finds cell references inside A1-style formulas so they can
// be shifted (to expand shared formulas) or normalised into patterns (to
// summarise a column of formulas as one line).
package formula

import (
	"errors"
	"fmt"
	"regexp"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
)

type refKind uint8

const (
	cellRef refKind = iota
	colRef          // the A in A:C
	rowRef          // the 3 in 3:5
)

// part is either literal text or a reference.
type part struct {
	text   string
	isRef  bool
	kind   refKind
	row    int
	col    int
	rowAbs bool
	colAbs bool
	// qualified marks a reference with a sheet prefix. sheet names the
	// whole prefix: Sheet for Sheet!A1, Jan:Mar for Jan:Mar!A1.
	qualified bool
	sheet     string
}

// tokenize splits a formula into literal text and references. It skips
// string literals, quoted sheet names, structured references and function
// names; everything it does not recognise stays literal.
func tokenize(f string) []part { return tokenizeInto(make([]part, 0, len(f)/8+2), f) }

// scratch keeps the slices a formula is taken apart in for the next one, for
// functions that hold on to none of it: a large workbook has every formula
// taken apart several times in an edit.
type scratch[T any] struct{ pool sync.Pool }

func (s *scratch[T]) get() *[]T {
	if b, ok := s.pool.Get().(*[]T); ok {
		return b
	}
	b := make([]T, 0, 64)
	return &b
}

// put gives back b, used as far as ts goes (which may have outgrown it).
func (s *scratch[T]) put(b *[]T, ts []T) {
	clear(ts)
	*b = ts[:0]
	s.pool.Put(b)
}

var (
	tokens scratch[token]
	pieces scratch[part]
)

// tokenizeInto is tokenize, with parts to append to.
func tokenizeInto(parts []part, f string) []part {
	f = markNames(f) // of a text as typed
	lit := 0         // start of pending literal text
	flush := func(end int) {
		if end > lit {
			parts = append(parts, part{text: f[lit:end]})
		}
	}
	spans := spanPrefixes(f)
	sheet := "" // the sheet named before the last '!'
	for i := 0; i < len(f); {
		if len(spans) > 0 && spans[0].start == i {
			sheet, i = spans[0].sheet, spans[0].after
			spans = spans[1:]
			continue
		}
		c := f[i]
		switch {
		case c == '"':
			i = skipQuoted(f, i, '"')
			continue
		case c == '\'':
			j := skipQuoted(f, i, '\'')
			if j < len(f) && f[j] == '!' && j-i >= 2 {
				sheet = strings.ReplaceAll(f[i+1:j-1], "''", "'")
			}
			i = j
			continue
		case c == '[':
			depth := 0
			for i < len(f) {
				if f[i] == '[' {
					depth++
				} else if f[i] == ']' {
					depth--
					if depth == 0 {
						i++
						break
					}
				}
				i++
			}
			continue
		}
		if c > 127 && spaceAt(f, i) > 0 {
			i += spaceAt(f, i)
			continue
		}
		// A name begins with any letter or _: Översikt!B2 and _Raw!B2 are a sheet's as
		// Data!B2 is.
		if !(c == '$' || isAlpha(c) || isDigit(c) || c == '_' || c > 127) || i > 0 && (isWordChar(f[i-1]) && !spaceBefore(f, i) || f[i-1] == '\\') {
			i++
			continue
		}
		// Scan a whole word (letters, digits, $, _, .) to decide what it is.
		j := i
		for j < len(f) && (isWordChar(f[j]) && spaceAt(f, j) == 0 || f[j] == '$' || f[j] == '\\' || f[j] == '?') {
			j++ // \ and ? are in names: A1? is one
		}
		word := f[i:j]
		next := byte(0)
		if j < len(f) {
			next = f[j]
		}
		if next == '(' || next == '!' {
			if next == '!' {
				sheet = word
				if i > 0 && f[i-1] == ']' {
					// [1]Rates is another workbook's, not the Rates of this.
					sheet = f[max(strings.LastIndexByte(f[:i], '['), 0):i] + word
				}
			}
			i = j // function name or sheet name
			continue
		}
		if p, ok := parseRef(word); ok {
			// A row or column reference only counts as part of a range.
			if p.kind != cellRef && !(next == ':' || i > 0 && f[i-1] == ':') {
				i = j
				continue
			}
			flush(i)
			p.qualified = i > 0 && f[i-1] == '!'
			if p.qualified {
				p.sheet = sheet
			}
			parts = append(parts, p)
			lit = j
		}
		i = j
	}
	flush(len(f))
	return parts
}

func skipQuoted(f string, i int, q byte) int {
	i++
	for i < len(f) {
		if f[i] == q {
			if i+1 < len(f) && f[i+1] == q {
				i += 2
				continue
			}
			return i + 1
		}
		i++
	}
	return i
}

func isAlpha(c byte) bool    { return c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' }
func isDigit(c byte) bool    { return c >= '0' && c <= '9' }
func isWordChar(c byte) bool { return isAlpha(c) || isDigit(c) || c == '_' || c == '.' || c > 127 }

// NameChars is, for a regular expression's brackets, what a sheet's or a
// table's name holds where a formula writes it without quotes: ASCII's letters
// and digits, _ and ., and every letter past ASCII (Översikt, Продажи, 売上).
const NameChars = `A-Za-z0-9_.\x{80}-\x{10FFFF}`

// spaceAt is how long the space past ASCII at f[i:] is (a no-break one), 0 for
// none: it is of no name.
func spaceAt(f string, i int) int {
	if f[i] <= 127 {
		return 0
	}
	if r, n := utf8.DecodeRuneInString(f[i:]); unicode.IsSpace(r) {
		return n
	}
	return 0
}

func spaceBefore(f string, i int) bool {
	r, _ := utf8.DecodeLastRuneInString(f[:i])
	return r > 127 && unicode.IsSpace(r)
}

// parseRef recognises $A$1, A1, $A (column) and $3 (row).
func parseRef(w string) (part, bool) {
	p := part{isRef: true}
	i := 0
	if i < len(w) && w[i] == '$' {
		p.colAbs = true
		i++
	}
	ls := i
	for i < len(w) && isAlpha(w[i]) {
		i++
	}
	letters := w[ls:i]
	if letters == "" {
		// Row reference such as 3 or $3.
		n, err := strconv.Atoi(w[ls:])
		if err != nil || n < 1 || n > grid.MaxRows {
			return p, false
		}
		p.kind, p.row, p.rowAbs, p.colAbs = rowRef, n, p.colAbs, false
		return p, true
	}
	col, ok := grid.ColIndex(letters)
	if !ok {
		return p, false
	}
	p.col = col
	if i == len(w) {
		p.kind = colRef
		return p, true
	}
	if w[i] == '$' {
		p.rowAbs = true
		i++
	}
	n, err := strconv.Atoi(w[i:])
	if err != nil || n < 1 || n > grid.MaxRows || strings.ContainsAny(w[i:], "+-") {
		return p, false
	}
	p.row = n
	return p, true
}

func (p part) render() string {
	var b strings.Builder
	if p.kind != rowRef {
		if p.colAbs {
			b.WriteByte('$')
		}
		b.WriteString(grid.ColName(p.col))
	}
	if p.kind != colRef {
		if p.rowAbs {
			b.WriteByte('$')
		}
		b.WriteString(strconv.Itoa(p.row))
	}
	return b.String()
}

// Shift moves every relative reference by (dr, dc), as copying the formula
// that many rows and columns away would. References pushed off the sheet
// become #REF!, and so does a range with one end off it.
func Shift(f string, dr, dc int) (gives string) {
	defer asGiven(f, &gives)
	if dr == 0 && dc == 0 {
		return f
	}
	ps := tokenize(f)
	for i := range ps {
		p := &ps[i]
		if p.isRef && p.kind != rowRef && !p.colAbs {
			p.col += dc
		}
		if p.isRef && p.kind != colRef && !p.rowAbs {
			p.row += dr
		}
	}
	return renderOnSheet(ps)
}

// ShiftRows is Shift by rows alone, by one number for the references to the
// formula's own sheet, which name none, and by another for those that do.
func ShiftRows(f string, own, other int) (gives string) {
	defer asGiven(f, &gives)
	if own == 0 && other == 0 {
		return f
	}
	ps := tokenize(f)
	elsewhere := false
	for i := range ps {
		p := &ps[i]
		if !p.isRef || p.kind == colRef {
			continue
		}
		if end := i >= 2 && ps[i-1].text == ":" && ps[i-2].isRef; !end { // of Data!A1:B2
			elsewhere = p.qualified
		}
		if p.rowAbs {
			continue
		}
		if elsewhere {
			p.row += other
		} else {
			p.row += own
		}
	}
	return renderOnSheet(ps)
}

// renderOnSheet writes a formula whose references were moved: one off the
// sheet is #REF!, as is a range with an end off it (not #REF!:#REF!), as
// Excel writes them.
func renderOnSheet(ps []part) string {
	off := func(p part) bool {
		return p.kind != rowRef && (p.col < 1 || p.col > grid.MaxCols) || p.kind != colRef && (p.row < 1 || p.row > grid.MaxRows)
	}
	var b strings.Builder
	for i := 0; i < len(ps); i++ {
		p := ps[i]
		switch isRange := i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef; {
		case !p.isRef:
			b.WriteString(p.text)
		case isRange && (off(p) || off(ps[i+2])):
			b.WriteString("#REF!")
			i += 2
		case off(p):
			b.WriteString("#REF!")
		default:
			b.WriteString(p.render())
		}
	}
	return b.String()
}

// Pattern describes a formula relative to the cell holding it, so that
// formulas copied down a column share one Key. Display shows it in A1 style
// with {r} standing for the current row, e.g. "D{r}-E{r}".
func Pattern(f string, row, col int) (key, display string) {
	buf := pieces.get()
	ps := tokenizeInto(*buf, f)
	defer pieces.put(buf, ps)
	var d strings.Builder
	for _, p := range ps {
		if !p.isRef {
			d.WriteString(p.text)
			continue
		}
		if p.kind != rowRef {
			if p.colAbs {
				d.WriteString("$" + grid.ColName(p.col))
			} else {
				d.WriteString(grid.ColName(p.col))
			}
		}
		if p.kind != colRef {
			if p.rowAbs {
				d.WriteString("$" + strconv.Itoa(p.row))
			} else {
				off := p.row - row
				switch {
				case off == 0:
					d.WriteString("{r}")
				case off > 0:
					d.WriteString("{r+" + strconv.Itoa(off) + "}")
				default:
					d.WriteString("{r" + strconv.Itoa(off) + "}")
				}
			}
		}
	}
	return patternKey(ps, row, col, len(f)), showModern(d.String())
}

// PatternKey is Pattern without making the display text. Aligning two
// sheets compares all their formulas and displays few of them.
func PatternKey(f string, row, col int) string {
	buf := pieces.get()
	ps := tokenizeInto(*buf, f)
	defer pieces.put(buf, ps)
	return patternKey(ps, row, col, len(f))
}

func patternKey(ps []part, row, col, size int) string {
	var k strings.Builder
	k.Grow(size + 8)
	for _, p := range ps {
		if !p.isRef {
			k.WriteString(p.text)
			continue
		}
		if p.kind != rowRef {
			if p.colAbs {
				k.WriteString("C" + strconv.Itoa(p.col))
			} else {
				k.WriteString("C[" + strconv.Itoa(p.col-col) + "]")
			}
		}
		if p.kind != colRef {
			if p.rowAbs {
				k.WriteString("R" + strconv.Itoa(p.row))
			} else {
				off := p.row - row
				k.WriteString("R[" + strconv.Itoa(off) + "]")
			}
		}
	}
	return k.String()
}

var rowPlaceholder = regexp.MustCompile(`\{r([+-]\d+)?\}`)

// HasRowPlaceholder reports whether f uses {r}, the notation Pattern
// produces.
func HasRowPlaceholder(f string) bool {
	return strings.Contains(f, "{r") && rowPlaceholder.MatchString(f)
}

// FillRow replaces {r}, {r+1}, {r-2}, ... with row numbers counted from
// row, so a pattern from peek can be written back to any row.
func FillRow(f string, row int) string {
	if !strings.Contains(f, "{r") {
		return f
	}
	return rowPlaceholder.ReplaceAllStringFunc(f, func(m string) string {
		off := 0
		if len(m) > 3 {
			off, _ = strconv.Atoi(m[2 : len(m)-1])
		}
		return strconv.Itoa(row + off)
	})
}

// CrossSheet reports whether the formula refers to another sheet or file.
func CrossSheet(f string) bool {
	for i := 0; i < len(f); i++ {
		switch f[i] {
		case '"':
			i = skipQuoted(f, i, '"') - 1
		case '!':
			return true
		}
	}
	return false
}

// SameRowColumns lists the columns a formula in the given row reads from its
// own row on the same sheet (D{r} and E{r} in =D{r}*E{r}).
func SameRowColumns(f string, row int) []int {
	var cols []int
	for _, p := range tokenize(f) {
		if p.isRef && p.kind == cellRef && !p.qualified && !p.rowAbs && p.row == row {
			cols = append(cols, p.col)
		}
	}
	return cols
}

// Divides reports whether a formula uses the division operator.
func Divides(f string) bool {
	for _, t := range lex(f) {
		if t.text == "/" {
			return true
		}
	}
	return false
}

// Multiplies reports whether a formula uses the multiplication operator.
func Multiplies(f string) bool {
	for _, t := range lex(f) {
		if t.text == "*" {
			return true
		}
	}
	return false
}

// Calls lists the functions a formula calls, upper case, without storage
// prefixes.
func Calls(f string) []string {
	var out []string
	for _, t := range lex(f) {
		if t.call {
			out = append(out, strings.ToUpper(bare(t.text)))
		}
	}
	return out
}

// DeleteLines rewrites a formula for deleting rows (or columns, with cols
// set) from..to of sheet target, as Excel does: references into the
// deleted lines become #REF!, ranges partly inside shrink, and references
// beyond move up (or left). home is the sheet holding the formula ("" for
// names, which are always qualified).
func DeleteLines(f, home, target string, cols bool, from, to int) string {
	return deleteLines(f, home, target, cols, func(v int) (int, bool) {
		switch {
		case v < from:
			return v, true
		case v <= to:
			return from, false
		}
		return v - (to - from + 1), true
	})
}

// DeleteRows rewrites every reference just once for a bottom-up series of deletions.
func DeleteRows(f, home, target string, rows *grid.Deletions) string {
	return deleteLines(f, home, target, false, rows.Now)
}

func deleteLines(f, home, target string, cols bool, now func(int) (int, bool)) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	changed := false
	sheetOf := func(p part) string {
		if p.qualified {
			return p.sheet
		}
		return home
	}
	line := func(p part) (int, bool) {
		switch {
		case cols && p.kind != rowRef:
			return p.col, true
		case !cols && p.kind != colRef:
			return p.row, true
		}
		return 0, false // a whole row is untouched by deleting columns, and vice versa
	}
	set := func(p *part, v int) {
		if cols {
			p.col = v
		} else {
			p.row = v
		}
	}
	for i := 0; i < len(ps); i++ {
		p := &ps[i]
		if !p.isRef {
			continue
		}
		isRange := i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef
		if !strings.EqualFold(sheetOf(*p), target) {
			if isRange {
				i += 2 // its second half is on the first half's sheet
			}
			continue
		}
		// A range: ref ':' ref.
		if isRange {
			q := &ps[i+2]
			a, aok := line(*p)
			b, bok := line(*q)
			if aok && bok {
				lo, hi := p, q
				if a > b {
					lo, hi, a, b = q, p, b, a
				}
				first, _ := now(a)
				last, kept := now(b)
				if !kept {
					last-- // now gave the next surviving line
				}
				if first > last {
					*p = part{text: "#REF!"}
					ps[i+1].text, *q = "", part{}
					changed = true
				} else if first != a || last != b {
					set(lo, first)
					set(hi, last)
					changed = true
				}
			}
			i += 2
			continue
		}
		if v, ok := line(*p); ok {
			n, kept := now(v)
			if !kept && p.kind == cellRef {
				*p = part{text: "#REF!"}
				changed = true
			} else if kept && n != v {
				set(p, n)
				changed = true
			}
		}
	}
	if !changed {
		return f
	}
	var b strings.Builder
	for _, p := range ps {
		if p.isRef {
			b.WriteString(p.render())
		} else {
			b.WriteString(p.text)
		}
	}
	return b.String()
}

// InsertLines rewrites a formula for inserting n rows (or columns, with
// cols set) before line at of sheet target: references at or beyond it move
// down (or right), so ranges spanning the insertion grow. home is the sheet
// holding the formula ("" for names).
func InsertLines(f, home, target string, cols bool, at, n int) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	changed := false
	for i := range ps {
		p := &ps[i]
		if !p.isRef {
			continue
		}
		sheet := home
		if p.qualified {
			sheet = p.sheet
		} else if i >= 2 && !ps[i-1].isRef && ps[i-1].text == ":" && ps[i-2].isRef && ps[i-2].qualified {
			sheet = ps[i-2].sheet // second half of Sheet!A1:B2
		}
		if !strings.EqualFold(sheet, target) {
			continue
		}
		switch {
		case cols && p.kind != rowRef && p.col >= at:
			p.col += n
			changed = true
		case !cols && p.kind != colRef && p.row >= at:
			p.row += n
			changed = true
		}
		// A range to the end of the sheet still goes to its end, while its first cell is on it.
		if i >= 2 && !ps[i-1].isRef && ps[i-1].text == ":" && ps[i-2].isRef {
			if from := &ps[i-2]; !cols && p.kind != colRef && from.kind != colRef && from.row <= grid.MaxRows {
				p.row = min(p.row, grid.MaxRows)
			} else if cols && p.kind != rowRef && from.kind != rowRef && from.col <= grid.MaxCols {
				p.col = min(p.col, grid.MaxCols)
			}
		}
	}
	if !changed {
		return f
	}
	return renderOnSheet(ps)
}

// ExtendRanges moves the end of ranges on sheet target that end at row
// from down to row to: a total's =SUM(B4:B9) becomes =SUM(B4:B12) when rows
// are added right above it. home is the sheet holding the formula.
func ExtendRanges(f, home, target string, from, to int) string {
	return ExtendRangesIn(f, home, target, from, to, 1, grid.MaxCols)
}

// GrowRanges grows the ranges on sheet target that cover a table's
// column from its first data row r1 (or above) to its last, from, so that
// they end at row to: what Excel does to references to a table's columns
// when rows are added to it. Ranges covering part of the column stay, as
// do running ranges, fixed at the top and relative at the end
// (=SUM($B$2:B9), filled down): they reach the row of their formula, not
// the end of the column. home is the sheet holding the formula.
func GrowRanges(f, home, target string, r1, from, to, c1, c2 int) string {
	return growRanges(f, home, target, r1, from, to, c1, c2, false)
}

// GrowAllRanges is GrowRanges with the running ranges too: for a formula that
// is on no row of the table, whose range is the column's, however it is fixed.
func GrowAllRanges(f, home, target string, r1, from, to, c1, c2 int) string {
	return growRanges(f, home, target, r1, from, to, c1, c2, true)
}

func growRanges(f, home, target string, r1, from, to, c1, c2 int, all bool) (gives string) {
	defer asGiven(f, &gives)
	if !strings.Contains(f, ":") {
		return f
	}
	ps := tokenize(f)
	changed := false
	for i := 0; i+2 < len(ps); i++ {
		a, sep, b := &ps[i], ps[i+1], &ps[i+2]
		if !a.isRef || sep.isRef || sep.text != ":" || !b.isRef || a.kind != cellRef || b.kind != cellRef {
			continue
		}
		sheet := home
		if a.qualified {
			sheet = a.sheet
		}
		running := !all && a.rowAbs && !b.rowAbs
		if strings.EqualFold(sheet, target) && b.row == from && a.row <= r1 && min(a.col, b.col) >= c1 && max(a.col, b.col) <= c2 && !running {
			b.row = to
			changed = true
		}
		i += 2
	}
	if !changed {
		return f
	}
	var out strings.Builder
	for _, p := range ps {
		if p.isRef {
			out.WriteString(p.render())
		} else {
			out.WriteString(p.text)
		}
	}
	return out.String()
}

// GrowUp takes n rows inserted at a table's first data row, at, into the
// ranges on sheet target over all of its data rows (at..last, before the
// insert) and only its columns c1..c2: a formula InsertLines moved past them
// reads them too, as Excel has it. Other ranges move as with any insert.
func GrowUp(f, home, target string, at, n, last, c1, c2 int) (gives string) {
	defer asGiven(f, &gives)
	if !strings.Contains(f, ":") {
		return f
	}
	ps := tokenize(f)
	changed := false
	for i := 0; i+2 < len(ps); i++ {
		a, sep, b := &ps[i], ps[i+1], &ps[i+2]
		if !a.isRef || sep.isRef || sep.text != ":" || !b.isRef || a.kind != cellRef || b.kind != cellRef {
			continue
		}
		sheet := home
		if a.qualified {
			sheet = a.sheet
		}
		running := a.rowAbs && !b.rowAbs
		if strings.EqualFold(sheet, target) && a.row == at+n && b.row == last+n && min(a.col, b.col) >= c1 && max(a.col, b.col) <= c2 && !running {
			a.row = at
			changed = true
		}
		i += 2
	}
	if !changed {
		return f
	}
	var out strings.Builder
	for _, p := range ps {
		if p.isRef {
			out.WriteString(p.render())
		} else {
			out.WriteString(p.text)
		}
	}
	return out.String()
}

// ExtendRangesIn is ExtendRanges for the ranges within columns c1..c2 only.
func ExtendRangesIn(f, home, target string, from, to, c1, c2 int) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	changed := false
	for i := 0; i+2 < len(ps); i++ {
		a, sep, b := &ps[i], ps[i+1], &ps[i+2]
		if !a.isRef || sep.isRef || sep.text != ":" || !b.isRef || a.kind != cellRef || b.kind != cellRef {
			continue
		}
		sheet := home
		if a.qualified {
			sheet = a.sheet
		}
		if strings.EqualFold(sheet, target) && b.row == from && a.row <= from && min(a.col, b.col) >= c1 && max(a.col, b.col) <= c2 {
			b.row = to
			changed = true
		}
		i += 2
	}
	if !changed {
		return f
	}
	var out strings.Builder
	for _, p := range ps {
		if p.isRef {
			out.WriteString(p.render())
		} else {
			out.WriteString(p.text)
		}
	}
	return out.String()
}

// Ref is a cell or range a formula refers to.
type Ref struct {
	Sheet string // "" for the formula's own sheet
	Range grid.Range
}

// Refs lists the cells and ranges a formula refers to. Whole rows and
// columns extend to the sheet limits.
func Refs(f string) []Ref {
	buf := pieces.get()
	ps := tokenizeInto(*buf, f)
	defer func() { pieces.put(buf, ps) }()
	var out []Ref
	bounds := func(p part) grid.Range {
		switch p.kind {
		case colRef:
			return grid.Range{R1: 1, C1: p.col, R2: grid.MaxRows, C2: p.col}
		case rowRef:
			return grid.Range{R1: p.row, C1: 1, R2: p.row, C2: grid.MaxCols}
		}
		return grid.Range{R1: p.row, C1: p.col, R2: p.row, C2: p.col}
	}
	for i := 0; i < len(ps); i++ {
		p := ps[i]
		if !p.isRef {
			continue
		}
		r := Ref{Range: bounds(p)}
		if p.qualified {
			r.Sheet = p.sheet
		}
		other := p.qualified && external(ps, i)
		if i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef {
			r.Range = r.Range.Union(bounds(ps[i+2]))
			i += 2
		}
		if other {
			continue // [1]Rates!B2 is no cell of this workbook's Rates
		}
		out = append(out, r)
	}
	return out
}

// Numbers lists the numeric constants written in a formula (not row
// numbers of references or ranges like 3:5).
func Numbers(f string) []float64 {
	ts := lex(f)
	var out []float64
	for i, t := range ts {
		if !t.word || t.call {
			continue
		}
		if i > 0 && ts[i-1].text == ":" || i+1 < len(ts) && ts[i+1].text == ":" {
			continue
		}
		if n, err := strconv.ParseFloat(t.text, 64); err == nil {
			out = append(out, n)
		}
	}
	return out
}

// Check finds what makes a formula unreadable to Excel, which offers to
// repair a file holding one: unclosed quotes or brackets, or an operator
// with nothing after it. It does not know the functions, so =NOPE(1)
// passes (Excel answers #NAME?), but for what Excel cannot load (Loadable).
func Check(f string) error {
	f = strings.TrimPrefix(strings.TrimSpace(f), "=")
	if strings.TrimSpace(f) == "" {
		return errors.New("it is empty")
	}
	var stack []byte
	var at []int // where each open bracket is
	closer := map[byte]byte{'(': ')', '{': '}', '[': ']'}
	last := byte(0) // the last character outside quotes, not a blank
	for i := 0; i < len(f); i++ {
		c := f[i]
		if len(stack) > 0 && stack[len(stack)-1] == '[' {
			// Inside a structured reference: ' escapes the next character.
			switch c {
			case '\'':
				i++
			case '[':
				stack, at = append(stack, c), append(at, i)
			case ']':
				stack, at = stack[:len(stack)-1], at[:len(at)-1]
			}
			last = c
			continue
		}
		switch c {
		case '"', '\'':
			j := i + 1
			for ; j < len(f); j++ {
				if f[j] == c {
					if j+1 < len(f) && f[j+1] == c { // "" inside a string
						j++
						continue
					}
					break
				}
			}
			if j >= len(f) {
				return fmt.Errorf("the %c at position %d is not closed", c, i+2)
			}
			i, last = j, c
			continue
		case '(', '{', '[':
			stack, at = append(stack, c), append(at, i)
		case ')', '}', ']':
			if len(stack) == 0 || closer[stack[len(stack)-1]] != c {
				return fmt.Errorf("the %c at position %d closes nothing", c, i+2)
			}
			stack, at = stack[:len(stack)-1], at[:len(at)-1]
		}
		if c != ' ' && c != '\t' && c != '\n' && c != '\r' {
			last = c
		}
	}
	if n := len(stack); n > 0 {
		return fmt.Errorf("the %c at position %d is not closed", stack[n-1], at[n-1]+2)
	}
	if strings.IndexByte("+-*/^&=<>,(:", last) >= 0 {
		return fmt.Errorf("it ends with %q", string(last))
	}
	if err := Loadable(ToFile(f)); err != nil {
		return notLoadable{err}
	}
	return checkParameters(f)
}

// notLoadable is why Excel cannot load a formula that reads well.
type notLoadable struct{ error }

func (e notLoadable) Unwrap() error { return e.error }

// shortly is a formula as a message quotes it: one that is too long has hundreds of lines.
func shortly(f string) string {
	if r := []rune(f); len(r) > 200 {
		return string(r[:120]) + "…" + string(r[len(r)-20:])
	}
	return f
}

// Explain says what Check found in a formula, naming the formula.
func Explain(f string, err error) error {
	f = strings.TrimPrefix(strings.TrimSpace(f), "=")
	if e := (notLoadable{}); errors.As(err, &e) {
		return fmt.Errorf("Excel cannot load =%s: %w", shortly(f), e.error)
	}
	if e := (overLimit{}); errors.As(err, &e) {
		return fmt.Errorf("Excel does not take =%s: %w", shortly(f), e.error)
	}
	return fmt.Errorf("=%s is not a valid formula: %w", f, err)
}
