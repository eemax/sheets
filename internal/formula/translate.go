package formula

import (
	"errors"
	"regexp"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// Translation of formulas into a form a calculator without table references
// can evaluate, with the same result. It is for calculating only; files keep
// the formulas as written.

// Table is an Excel table as structured references see it.
type Table struct {
	Name    string
	Sheet   string
	Ref     grid.Range
	Headers int // header rows at the top of Ref
	Totals  int // totals rows at the bottom
	Columns []string
}

// ExpandTables replaces the structured references of a formula in cell
// (row, col) of sheet with the cells they stand for. ok is false when one
// cannot be read, or stands for several cells where a plain range would
// not mean the same (a column used in arithmetic, which Excel 365
// spills). In an array formula (array) it does: both are every cell, as in
// {=MAX(IF(Sales[Name]=D4,Sales[Date],0))}. This row of a table (@) in a
// row it has no data in, or on another sheet, is #VALUE!, as in Excel.
func ExpandTables(f, sheet string, row, col int, tables []Table, array bool) (out string, ok bool) {
	if len(tables) == 0 && !strings.Contains(f, "[") {
		return f, true
	}
	find := func(name string) *Table {
		for i := range tables {
			if strings.EqualFold(tables[i].Name, name) {
				return &tables[i]
			}
		}
		return nil
	}
	var b strings.Builder
	changed := false
	ts := lex(f)
	bound := boundWords(ts) // LET(sales,2,sales*2): not the table's
	for i := 0; i < len(ts); i++ {
		t := ts[i]
		if end, other := otherBook(ts, i); other {
			b.WriteString(join(ts[i : end+1])) // [1]Sheet!A1, [1]!Sales[Units]: another workbook
			i = end
			continue
		}
		var tbl *Table
		var spec string
		switch {
		case t.word && !t.call && i+1 < len(ts) && strings.HasPrefix(ts[i+1].text, "[") && (i == 0 || ts[i-1].text != "!"):
			if tbl = find(bare(t.text)); tbl == nil {
				return f, false // an unknown table
			}
			spec = ts[i+1].text
			i++
		case strings.HasPrefix(t.text, "["):
			for k := range tables {
				if strings.EqualFold(tables[k].Sheet, sheet) && tables[k].Ref.Contains(row, col) {
					tbl = &tables[k]
				}
			}
			if tbl == nil {
				return f, false
			}
			spec = t.text
		case t.word && !t.call && !bound[i] && (i == 0 || ts[i-1].text != "!") && (i+1 >= len(ts) || ts[i+1].text != "!") && find(bare(t.text)) != nil:
			tbl, spec = find(bare(t.text)), "[#Data]" // the table's name alone: its data
		default:
			b.WriteString(t.text)
			continue
		}
		at := row
		if !strings.EqualFold(tbl.Sheet, sheet) {
			at = 0 // the table has no row here, whatever the number
		}
		rg, err := tbl.cells(spec, at)
		if err == errNoRow || err == errNoTotals {
			b.WriteString(map[bool]string{true: "#VALUE!", false: "#REF!"}[err == errNoRow])
			changed = true
			continue
		}
		if err != nil {
			return f, false
		}
		if !array && (rg.Rows() > 1 || rg.Cols() > 1) {
			// A range: the same only as a whole argument of a function.
			prev, next := lastNonSpace(b.String()), ""
			for k := i + 1; k < len(ts); k++ {
				if strings.TrimSpace(ts[k].text) != "" {
					next = ts[k].text
					break
				}
			}
			if prev != "(" && prev != "," || next != ")" && next != "," {
				return f, false
			}
		}
		b.WriteString(absRef(tbl.Sheet, rg))
		changed = true
	}
	if !changed {
		return f, true
	}
	return b.String(), true
}

func lastNonSpace(s string) string {
	s = strings.TrimRight(s, " \t\r\n")
	if s == "" {
		return ""
	}
	return s[len(s)-1:]
}

func absRef(sheet string, rg grid.Range) string {
	cell := func(r, c int) string { return "$" + grid.ColName(c) + "$" + strconv.Itoa(r) }
	out := grid.QuoteSheet(sheet) + "!" + cell(rg.R1, rg.C1)
	if rg.Rows() > 1 || rg.Cols() > 1 {
		out += ":" + cell(rg.R2, rg.C2)
	}
	return out
}

type specError struct{}

func (specError) Error() string { return "structured reference not understood" }

// errNoRow is this row (@) of a table asked for where it has none: #VALUE!.
var errNoRow = errors.New("the table has no data in this row")

// errNoTotals is the total row of a table that shows none: #REF!.
var errNoTotals = errors.New("the table has no total row")

// parseSpec reads a structured reference specifier ("[Units]", "[@Units]",
// "[[#Totals],[Units]]", "[[Units]:[Price]]"): its special items, and column
// names, one or a span of two.
func parseSpec(spec string) (rows, cols []string, err error) {
	if len(spec) < 2 || spec[0] != '[' || spec[len(spec)-1] != ']' {
		return nil, nil, specError{}
	}
	inner := spec[1 : len(spec)-1]
	switch {
	case strings.HasPrefix(inner, "@"):
		rows = []string{"#This Row"}
		if rest := inner[1:]; rest != "" {
			if strings.HasPrefix(rest, "[") {
				if cols, err = specItems(rest); err != nil {
					return nil, nil, err
				}
				for i := range cols {
					cols[i] = UnescapeColumn(cols[i])
				}
			} else {
				cols = []string{UnescapeColumn(rest)}
			}
		}
	case strings.HasPrefix(inner, "["):
		items, err := specItems(inner)
		if err != nil {
			return nil, nil, err
		}
		for _, it := range items {
			if strings.HasPrefix(it, "#") {
				rows = append(rows, it)
			} else {
				cols = append(cols, UnescapeColumn(it))
			}
		}
	case strings.HasPrefix(inner, "#"):
		rows = []string{inner}
	case inner == "":
		rows = []string{"#Data"}
	default:
		cols = []string{UnescapeColumn(inner)}
	}
	return rows, cols, nil
}

// Unknown is the first Excel table, or column of one, that a formula names
// and tables do not have; "" when there is none. own is the table the
// formula stands in, whose name it may leave out ([@Price]).
func Unknown(f, own string, tables []Table) (table, column string) {
	ts := lex(f)
	for i := 0; i < len(ts); i++ {
		if end, other := otherBook(ts, i); other {
			i = end
			continue
		}
		t := ts[i]
		if !strings.HasPrefix(t.text, "[") {
			continue
		}
		name := own
		if i > 0 && ts[i-1].word && !ts[i-1].call {
			if i > 1 && ts[i-2].text == "!" {
				continue // another workbook's
			}
			name = bare(ts[i-1].text)
		}
		at := -1
		for k := range tables {
			if strings.EqualFold(tables[k].Name, name) {
				at = k
			}
		}
		if at < 0 {
			return name, ""
		}
		_, cols, err := parseSpec(t.text)
		if err != nil {
			continue
		}
		for _, c := range cols {
			if _, ok := tables[at].column(c); !ok {
				return tables[at].Name, c
			}
		}
	}
	return "", ""
}

// cells reads a structured reference specifier (see parseSpec) into the
// cells it means for a formula on row (0: none of its rows).
func (t *Table) cells(spec string, row int) (grid.Range, error) {
	first, last := t.Ref.R1+t.Headers, t.Ref.R2-t.Totals
	rows, cols, err := parseSpec(spec)
	if err != nil {
		return grid.Range{}, err
	}
	if len(rows) == 0 {
		rows = []string{"#Data"}
	}
	rg, noRow, noTotals := grid.Range{R1: -1}, false, false
	add := func(r1, r2 int) {
		if rg.R1 < 0 {
			rg.R1, rg.R2 = r1, r2
		} else {
			rg.R1, rg.R2 = min(rg.R1, r1), max(rg.R2, r2)
		}
	}
	for _, r := range rows {
		switch strings.ToUpper(r) {
		case "#ALL":
			add(t.Ref.R1, t.Ref.R2)
		case "#DATA":
			if first > last {
				return grid.Range{}, specError{}
			}
			add(first, last)
		case "#HEADERS":
			if t.Headers == 0 {
				return grid.Range{}, specError{}
			}
			add(t.Ref.R1, t.Ref.R1+t.Headers-1)
		case "#TOTALS":
			if t.Totals == 0 {
				if len(rows) == 1 {
					noTotals = true
				}
				continue // #REF! alone; with others, nothing more
			}
			add(t.Ref.R2-t.Totals+1, t.Ref.R2)
		case "#THIS ROW":
			if row < first || row > last {
				noRow = true
				continue
			}
			add(row, row)
		default:
			return grid.Range{}, specError{}
		}
	}
	rg.C1, rg.C2 = t.Ref.C1, t.Ref.C2
	if len(cols) > 0 {
		c1, ok1 := t.column(cols[0])
		c2, ok2 := t.column(cols[len(cols)-1])
		if !ok1 || !ok2 || len(cols) > 2 {
			return grid.Range{}, specError{}
		}
		rg.C1, rg.C2 = min(c1, c2), max(c1, c2)
	}
	if noRow {
		if len(rows) > 1 {
			return grid.Range{}, specError{} // this row goes with no other
		}
		return grid.Range{}, errNoRow
	}
	if noTotals {
		return grid.Range{}, errNoTotals
	}
	// Specials must make one block: #Headers with #Totals skips the data.
	if len(rows) == 2 && strings.EqualFold(rows[0], "#Headers") && strings.EqualFold(rows[1], "#Totals") {
		return grid.Range{}, specError{}
	}
	return rg, nil
}

// fileEscape is a character as files escape it.
var fileEscape = regexp.MustCompile(`_x[0-9A-Fa-f]{4}_`)

func (t *Table) column(name string) (int, bool) {
	typed := fileEscape.ReplaceAllStringFunc(name, func(m string) string {
		n, _ := strconv.ParseUint(m[2:6], 16, 16)
		return string(rune(n))
	})
	for i, c := range t.Columns {
		// A file may name a column with its line breaks as _x000a_.
		if strings.EqualFold(c, name) || strings.EqualFold(c, typed) {
			return t.Ref.C1 + i, true
		}
	}
	return 0, false
}

// bareItem returns the index after a column name without brackets of its own
// among the items of a specifier: XlsxWriter writes [@Units] as
// [[#This Row],Units], which Excel reads.
func bareItem(s string, i int) int {
	for ; i < len(s) && s[i] != ',' && s[i] != ':' && s[i] != '['; i++ {
		if s[i] == '\'' {
			i++
		}
	}
	return min(i, len(s))
}

// specItems splits "[#Data],[Units]" or "[Units]:[Price]" into its items,
// still escaped: [#All] is a row selector but ['#All] is a column.
func specItems(s string) ([]string, error) {
	var out []string
	for i := 0; i < len(s); {
		switch s[i] {
		case '[':
			end := closeBracket(s, i)
			if end < 0 {
				return nil, specError{}
			}
			out = append(out, s[i+1:end-1])
			i = end
		case ',', ':', ' ':
			i++
		default:
			end := bareItem(s, i)
			out = append(out, strings.TrimRight(s[i:end], " "))
			i = end
		}
	}
	return out, nil
}

// Indirect resolves one reference made of text, not a formula. In particular
// the text has to end where the specifier does: it cannot make a call.
func (t Table) Indirect(text, sheet string, row, col int) (grid.Range, bool) {
	name, _, bracket := strings.Cut(text, "[")
	if name == "" {
		if !bracket || !strings.EqualFold(t.Sheet, sheet) || !t.Ref.Contains(row, col) {
			return grid.Range{}, false
		}
	} else if !strings.EqualFold(t.Name, name) {
		return grid.Range{}, false
	}
	spec := "[#Data]"
	if bracket {
		spec = text[len(name):]
		if closeBracket(spec, 0) != len(spec) {
			return grid.Range{}, false
		}
	}
	if !strings.EqualFold(t.Sheet, sheet) {
		row = 0
	}
	rg, err := t.cells(spec, row)
	return rg, err == nil
}
