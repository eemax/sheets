package formula

import (
	"fmt"
	"regexp"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// A table column added or removed moves cells sideways in the table's rows
// alone. References follow as Excel's do: those wholly within the rows, as
// if whole columns came or went; others stay.

// InsertCells rewrites a formula for n columns of cells put in before
// column at, in rows r1..r2 of sheet target.
func InsertCells(f, home, target string, r1, r2, at, n int) string {
	return inRows(f, home, target, r1, r2, func(ref string) string { return InsertLines(ref, target, target, true, at, n) })
}

// DeleteCells rewrites a formula for the cells of columns from..to taken
// out of rows r1..r2 of sheet target.
func DeleteCells(f, home, target string, r1, r2, from, to int) string {
	return inRows(f, home, target, r1, r2, func(ref string) string { return DeleteLines(ref, target, target, true, from, to) })
}

// InsertCellsDown rewrites a formula for n rows of cells put in before row at,
// in columns c1..c2 of sheet target: the cells below move down.
func InsertCellsDown(f, home, target string, c1, c2, at, n int) string {
	return inCols(f, home, target, c1, c2, func(ref string) string { return InsertLines(ref, target, target, false, at, n) })
}

// DeleteCellsUp rewrites a formula for the cells of rows from..to taken out of
// columns c1..c2 of sheet target: the cells below move up.
func DeleteCellsUp(f, home, target string, c1, c2, from, to int) string {
	return inCols(f, home, target, c1, c2, func(ref string) string { return DeleteLines(ref, target, target, false, from, to) })
}

// FixedRefs has fn rewrite, one by one, the references of a formula whose rows
// are fixed ($B$6, $B$2:$B$5): those that say the same for each cell of a rule.
// fn is given each as a formula's own text would be, with home as its sheet.
func FixedRefs(f, home string, fn func(ref, home string) string) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	var out strings.Builder
	for i := 0; i < len(ps); i++ {
		p := ps[i]
		if !p.isRef {
			out.WriteString(p.text)
			continue
		}
		text, fixed := p.render(), p.rowAbs
		if i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef {
			text, fixed = text+":"+ps[i+2].render(), fixed && ps[i+2].rowAbs
			i += 2
		}
		sheet := home
		if p.qualified {
			sheet = p.sheet
		}
		if fixed && p.kind == cellRef {
			text = fn(text, sheet)
		}
		out.WriteString(text)
	}
	return out.String()
}

// MoveTotal rewrites a formula for a table's total row that goes from row from
// down to row to, over empty cells of columns c1..c2 of sheet target, as Excel
// resizes a table: references to it follow it, and the cells it passes move up
// a row. A range that held the row and where it goes keeps its end.
func MoveTotal(f, home, target string, c1, c2, from, to int) (gives string) {
	defer asGiven(f, &gives)
	at := func(row int) int {
		switch {
		case row == from:
			return to
		case row > from && row <= to:
			return row - 1
		}
		return row
	}
	return inCols(f, home, target, c1, c2, func(ref string) string {
		ps := tokenize(ref)
		if len(ps) == 1 {
			ps[0].row = at(ps[0].row)
			return ps[0].render()
		}
		a, b := &ps[0], &ps[2]
		top, end := min(a.row, b.row), max(a.row, b.row)
		if a.row > b.row {
			a, b = b, a
		}
		b.row = at(end)
		if top <= from && end == to {
			b.row = to
		}
		if a.row = at(top); a.row > b.row {
			b.row = a.row // the total row alone is left of it
		}
		return ps[0].render() + ":" + ps[2].render()
	})
}

// inRows runs fn over the references to sheet target wholly within rows
// r1..r2, each as its own text without the sheet.
func inRows(f, home, target string, r1, r2 int, fn func(ref string) string) string {
	return inBand(f, home, target, func(p part) bool { return p.kind == cellRef && p.row >= r1 && p.row <= r2 }, fn)
}

// inCols is inRows, for columns c1..c2.
func inCols(f, home, target string, c1, c2 int, fn func(ref string) string) string {
	return inBand(f, home, target, func(p part) bool { return p.kind == cellRef && p.col >= c1 && p.col <= c2 }, fn)
}

func inBand(f, home, target string, within func(part) bool, fn func(ref string) string) (gives string) {
	defer asGiven(f, &gives)
	ps := tokenize(f)
	var out strings.Builder
	changed := false
	for i := 0; i < len(ps); i++ {
		p := ps[i]
		if !p.isRef {
			out.WriteString(p.text)
			continue
		}
		text, ok := p.render(), within(p)
		if i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef {
			text, ok = text+":"+ps[i+2].render(), ok && within(ps[i+2])
			i += 2
		}
		sheet := home
		if p.qualified {
			sheet = p.sheet
		}
		if ok && strings.EqualFold(sheet, target) {
			if now := fn(text); now != text {
				text, changed = now, true
			}
		}
		out.WriteString(text)
	}
	if !changed {
		return f
	}
	return out.String()
}

// DropTableColumns rewrites structured references to columns of an Excel
// table that are gone (lower-cased names) to #REF!, as Excel does: one
// column (Sales[Units], [@Units]), or a span one of whose ends it was
// (Sales[[Units]:[Price]]); a span it was in the middle of stays. inTable
// is as in RenameTableColumns.
func DropTableColumns(f, table string, inTable bool, gone map[string]bool) string {
	var out strings.Builder
	changed := false
	for i := 0; i < len(f); {
		switch ch := f[i]; ch {
		case '"', '\'':
			j := closeQuote(f, i)
			out.WriteString(f[i:j])
			i = j
		case '[':
			end := closeBracket(f, i)
			if end < 0 {
				out.WriteString(f[i:])
				i = len(f)
				continue
			}
			j := i
			for j > 0 && identByte(f[j-1]) {
				j--
			}
			mine := j < i && strings.EqualFold(f[j:i], table) && !otherTable(f, j) ||
				j == i && inTable && (end == len(f) || !identByte(f[end]) && f[end] != '\'' && f[end] != '!')
			if mine && namesColumn(f[i:end], gone) {
				text := out.String()
				out.Reset()
				out.WriteString(text[:len(text)-(i-j)] + "#REF!")
				changed = true
			} else {
				out.WriteString(f[i:end])
			}
			i = end
		default:
			out.WriteByte(ch)
			i++
		}
	}
	if !changed {
		return f
	}
	return lostAnchors(out.String())
}

// namesColumn tells whether a bracketed specifier names one of the columns.
func namesColumn(group string, names map[string]bool) bool {
	inner := strings.TrimSpace(group[1 : len(group)-1])
	inner = strings.TrimPrefix(inner, "@")
	if !strings.HasPrefix(inner, "[") {
		return !strings.HasPrefix(inner, "#") && names[strings.ToLower(UnescapeColumn(inner))]
	}
	for i := 0; i < len(inner); {
		if strings.IndexByte(",: ", inner[i]) >= 0 {
			i++
			continue
		}
		if inner[i] != '[' {
			end := bareItem(inner, i)
			if names[strings.ToLower(UnescapeColumn(strings.TrimRight(inner[i:end], " ")))] {
				return true
			}
			i = end
			continue
		}
		end := closeBracket(inner, i)
		if end < 0 {
			return false
		}
		if name := inner[i+1 : end-1]; !strings.HasPrefix(name, "#") && names[strings.ToLower(UnescapeColumn(name))] {
			return true
		}
		i = end
	}
	return false
}

// HasRefs tells whether a formula refers to a cell by its address.
func HasRefs(f string) bool {
	return slices.ContainsFunc(tokenize(f), func(p part) bool { return p.isRef })
}

// HasRelativeRefs tells whether a formula refers to a cell by an address
// that moves as the formula is copied.
func HasRelativeRefs(f string) bool {
	for _, p := range tokenize(f) {
		if p.isRef && (p.kind != rowRef && !p.colAbs || p.kind != colRef && !p.rowAbs) {
			return true
		}
	}
	return false
}

// thisRowToFile writes the @ of structured references as the file stores
// it: Sales[@Price] is Sales[[#This Row],[Price]]. Excel does not open a
// file holding the short form. A reference without its table is left: only
// the cell it is in says which table (QualifyTable).
func thisRowToFile(f string) string {
	if !strings.Contains(f, "[@") {
		return f
	}
	var out strings.Builder
	for i := 0; i < len(f); {
		switch ch := f[i]; ch {
		case '"', '\'':
			j := closeQuote(f, i)
			out.WriteString(f[i:j])
			i = j
		case '[':
			end := closeBracket(f, i)
			if end < 0 {
				out.WriteString(f[i:])
				return out.String()
			}
			group := f[i:end]
			if inner, ok := strings.CutPrefix(group[1:len(group)-1], "@"); ok && i > 0 && identByte(f[i-1]) {
				switch inner = strings.TrimSpace(inner); {
				case inner == "":
					group = "[#This Row]"
				case strings.HasPrefix(inner, "["):
					group = "[[#This Row]," + inner + "]"
				default:
					group = "[[#This Row],[" + inner + "]]"
				}
			}
			out.WriteString(group)
			i = end
		default:
			out.WriteByte(ch)
			i++
		}
	}
	return out.String()
}

// QualifyTable names the table in structured references that leave it out,
// and spells out their @, as Excel stores them: [@Price] is
// Sales[[#This Row],[Price]] in the file.
func QualifyTable(f, table string) string {
	var out strings.Builder
	for i := 0; i < len(f); {
		switch ch := f[i]; ch {
		case '"', '\'':
			j := closeQuote(f, i)
			out.WriteString(f[i:j])
			i = j
		case '[':
			end := closeBracket(f, i)
			if end < 0 {
				out.WriteString(f[i:])
				return thisRowToFile(out.String())
			}
			bare := i == 0 || !identByte(f[i-1])
			if bare && (end == len(f) || !identByte(f[end]) && f[end] != '\'' && f[end] != '!') {
				out.WriteString(table)
			}
			out.WriteString(f[i:end])
			i = end
		default:
			out.WriteByte(ch)
			i++
		}
	}
	return thisRowToFile(out.String())
}

var thisRow = regexp.MustCompile(`(?i)\[\[#This Row\],(\[(?:[^\[\]']|'.)*\](?::\[(?:[^\[\]']|'.)*\])?)\]`)

// AsTyped shows a formula of a cell in an Excel table as it is typed there:
// [@Price] for Sales[[#This Row],[Price]].
func AsTyped(f, table string) string {
	for _, m := range thisRow.FindAllString(f, -1) {
		if i := strings.Index(f, table+m); i < 0 || i > 0 && f[i-1] == '!' {
			continue // another workbook's
		}
		cols := thisRow.FindStringSubmatch(m)[1]
		short := "[@" + cols + "]"
		if name := cols[1 : len(cols)-1]; plainColumn(name) {
			short = "[@" + name + "]"
		}
		f = strings.Replace(f, table+m, short, 1)
	}
	return f
}

// OnSheet names the sheet in a formula's references that name none.
func OnSheet(f, sheet string) (gives string) {
	defer asGiven(f, &gives)
	var b strings.Builder
	ps := tokenize(f)
	for i, p := range ps {
		if !p.isRef {
			b.WriteString(p.text)
			continue
		}
		end := i >= 2 && ps[i-1].text == ":" && ps[i-2].isRef // of A1:B2
		if !p.qualified && !end {
			b.WriteString(grid.QuoteSheet(sheet) + "!")
		}
		b.WriteString(p.render())
	}
	return b.String()
}

// OffSheet undoes OnSheet.
func OffSheet(f, sheet string) (gives string) {
	defer asGiven(f, &gives)
	var b strings.Builder
	ps := tokenize(f)
	for i, p := range ps {
		switch {
		case p.isRef:
			b.WriteString(p.render())
		case i+1 < len(ps) && ps[i+1].isRef && ps[i+1].sheet == sheet:
			b.WriteString(strings.TrimSuffix(p.text, grid.QuoteSheet(sheet)+"!"))
		default:
			b.WriteString(p.text)
		}
	}
	return b.String()
}

// RelativeRefs gives how far the relative references of a formula held in a
// cell are from it, in rows and in columns, each number once; ranges tells
// whether one of them is the end of a range.
func RelativeRefs(f string, row, col int) (rows, cols []int, ranges bool) {
	ps := tokenize(f)
	for i, p := range ps {
		if !p.isRef {
			continue
		}
		if p.kind != colRef && !p.rowAbs && !slices.Contains(rows, p.row-row) {
			rows = append(rows, p.row-row)
		}
		if p.kind != rowRef && !p.colAbs && !slices.Contains(cols, p.col-col) {
			cols = append(cols, p.col-col)
		}
		ranges = ranges || i+2 < len(ps) && !ps[i+1].isRef && ps[i+1].text == ":" && ps[i+2].isRef
	}
	return rows, cols, ranges
}

// AsFrom writes a formula with its relative references as distances from the
// cell that holds it: two cells hold the same formula, filled from one to the
// other, where this is the same.
func AsFrom(f string, row, col int) string {
	var out strings.Builder
	for _, p := range tokenize(f) {
		if !p.isRef {
			out.WriteString(p.text)
			continue
		}
		out.WriteString("\x00" + p.sheet)
		if p.kind != colRef {
			if p.rowAbs {
				fmt.Fprintf(&out, "\x00R%d", p.row)
			} else {
				fmt.Fprintf(&out, "\x00R[%d]", p.row-row)
			}
		}
		if p.kind != rowRef {
			if p.colAbs {
				fmt.Fprintf(&out, "\x00C%d", p.col)
			} else {
				fmt.Fprintf(&out, "\x00C[%d]", p.col-col)
			}
		}
	}
	return out.String()
}
