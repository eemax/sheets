package formula

import (
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
)

// tableAt reads the reference to a table of this workbook at ts[i]: its name
// ("" for [@Price], which names none), its specifier ("" for the name alone)
// and the last token of it.
func tableAt(ts []token, i int) (name, spec string, end int, ok bool) {
	if isMarked(ts[i].text) {
		return "", "", i, false // a name of LET or LAMBDA
	}
	t := ts[i]
	switch {
	case t.word && !t.call && (i == 0 || ts[i-1].text != "!"):
		if i+1 < len(ts) && strings.HasPrefix(ts[i+1].text, "[") {
			return bare(t.text), ts[i+1].text, i + 1, true
		}
		if i+1 < len(ts) && ts[i+1].text == "!" {
			return "", "", i, false
		}
		return bare(t.text), "", i, true
	case strings.HasPrefix(t.text, "[") && len(t.text) > 1:
		return "", t.text, i, true
	}
	return "", "", i, false
}

// RenameTable rewrites the references to an Excel table for its new name.
func RenameTable(f, from, to string) string {
	if !mayUse(f, from) {
		return f
	}
	ts := lex(f)
	var bound map[int]bool
	changed := false
	for i := 0; i < len(ts); i++ {
		if end, other := otherBook(ts, i); other {
			i = end
			continue
		}
		name, spec, end, ok := tableAt(ts, i)
		if !ok || name == "" || !strings.EqualFold(name, from) {
			continue
		}
		if spec == "" {
			if bound == nil {
				bound = parameterUses(ts, from)
			}
			if bound[i] {
				continue
			}
		}
		ts[i].text, changed = to, true
		i = end
	}
	if !changed {
		return f
	}
	return join(ts)
}

// TableToCells replaces the references to an Excel table with the cells they
// stand for, as Excel does when it turns the table back into a range: absolute
// and on their sheet, but for the row of a reference to its own row
// ([@Units] becomes Data!$B2). What has no cells (the totals of a table that
// shows none) is #REF!, and its own row where it has none #VALUE!: what they
// show already.
func TableToCells(f, sheet string, row, col int, t Table) string {
	ts := lex(f)
	inside := strings.EqualFold(sheet, t.Sheet) && t.Ref.Contains(row, col)
	var bound map[int]bool
	var out strings.Builder
	changed := false
	for i := 0; i < len(ts); i++ {
		if end, other := otherBook(ts, i); other {
			out.WriteString(join(ts[i : end+1]))
			i = end
			continue
		}
		name, spec, end, ok := tableAt(ts, i)
		if !ok || name == "" && !inside || name != "" && !strings.EqualFold(name, t.Name) {
			// Another table's, its specifier with it.
			end = max(end, i)
			out.WriteString(join(ts[i : end+1]))
			i = end
			continue
		}
		if name != "" && spec == "" {
			if bound == nil {
				bound = parameterUses(ts, t.Name)
			}
			if bound[i] {
				out.WriteString(ts[i].text)
				continue
			}
		}
		if spec == "" {
			spec = "[#Data]"
		}
		rows, _, err := parseSpec(spec)
		own := err == nil && len(rows) > 0 && strings.EqualFold(rows[0], "#This Row")
		rg, err := t.cells(spec, row)
		switch {
		case err != nil && own:
			out.WriteString("#VALUE!")
		case err != nil:
			out.WriteString("#REF!")
		default:
			fix := "$"
			if own {
				fix = ""
			}
			cell := func(r, c int) string { return "$" + grid.ColName(c) + fix + strconv.Itoa(r) }
			out.WriteString(grid.QuoteSheet(t.Sheet) + "!" + cell(rg.R1, rg.C1))
			if rg.Rows() > 1 || rg.Cols() > 1 {
				out.WriteString(":" + cell(rg.R2, rg.C2))
			}
		}
		changed = true
		i = end
	}
	if !changed {
		return f
	}
	return lostAnchors(out.String())
}

// NamesOwnRow tells whether a formula asks an Excel table, by its name, for the
// row the formula is in: Sales[@Units].
func NamesOwnRow(f, table string) bool {
	return ownRows(f, func(name, spec string) bool { return strings.EqualFold(name, table) })
}

// SameRowTableColumns gives the columns read by [@Units] and Sales[@Units]
// on this sheet. A whole-column reference like Sales[Units] is not one.
func SameRowTableColumns(f string, sheet *grid.Sheet, row, col int) []int {
	var cols []int
	if !strings.Contains(f, "[") {
		return nil
	}
	ownRows(f, func(name, spec string) bool {
		for _, t := range sheet.Tables {
			if name == "" && !t.Range.Contains(row, col) || name != "" && !strings.EqualFold(t.Name, name) {
				continue
			}
			table := Table{Ref: t.Range, Totals: t.Totals, Columns: t.Columns}
			if !t.Headless {
				table.Headers = 1
			}
			if rg, err := table.cells(spec, row); err == nil {
				for c := rg.C1; c <= rg.C2; c++ {
					cols = append(cols, c)
				}
			}
			break
		}
		return false
	})
	return cols
}

// ownRows visits references to the formula's row until visit says to stop.
func ownRows(f string, visit func(name, spec string) bool) bool {
	ts := lex(f)
	for i := 0; i < len(ts); i++ {
		if end, other := otherBook(ts, i); other {
			i = end
			continue
		}
		name, spec, end, ok := tableAt(ts, i)
		if ok && spec != "" {
			if rows, _, err := parseSpec(spec); err == nil && len(rows) > 0 && strings.EqualFold(rows[0], "#This Row") && visit(name, spec) {
				return true
			}
		}
		i = max(i, end)
	}
	return false
}

// NamesTable tells whether a formula names an Excel table.
func NamesTable(f, table string) bool {
	return RenameTable(f, table, table+"_") != f
}
