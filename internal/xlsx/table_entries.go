package xlsx

import (
	"bytes"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Only an entry, not a sort, a rewrite or an automatic fill, gives a table
// a new calculated column. Keep its place until the table has finished
// taking in rows and columns typed next to it.
func (e *Editor) noteEntry(k cellKey, v input.Value) {
	e.dates.typed(k, v)
	if v.Entered && v.Formula != "" && (len(e.patches.tables) != 0 || strings.Contains(v.Formula, "[")) {
		e.entries.add(k, k.sheet)
	} else {
		e.entries.drop(k)
	}
}

// writtenFormula qualifies references after table growth. Keep a file's
// own spelling for automatic fills. Outside a table, DepsOf gives "" for
// an unqualified reference, skipping strings and links to other workbooks.
func (t *tableNow) writtenFormula(sheet string, row, col int, text string, entered bool) (string, error) {
	if !strings.Contains(text, "[") {
		return text, nil
	}
	if t != nil {
		if entered || !t.asColumn(text, row, col) {
			return formula.QualifyTable(text, t.name), nil
		}
	} else if entered && slices.Contains(formula.DepsOf(text).Tables, "") {
		return text, fmt.Errorf("%s!%s: =%s uses a column reference outside an Excel table; name the table (Sales[Price]) or use a cell address instead", grid.QuoteSheet(sheet), grid.CellName(row, col), formula.ShowAt(text))
	}
	return text, nil
}

// rememberColumns runs after the table takes in new columns, but before
// it takes in rows: a row typed below the table in the very same command
// gets the new formula too. The streaming editor hands that case over.
func (e *Editor) rememberColumns(sheet string) error {
	entries := e.entries.On(strings.ToLower(sheet))
	if entries == nil {
		return nil
	}
	for i, src := range e.patches.tables {
		t, ok := src.now(e.patches.rangeRewrites)
		if !ok || !strings.EqualFold(sheet, t.sheet) || !entries.hasRow(t.ref.R1+t.headers) {
			continue
		}
		set := t.enteredColumns(func(row, col int) string {
			if !entries.Has(row, col) || e.wasDynamic(sheet, grid.CellName(row, col)) {
				return ""
			}
			if _, legacy := e.legacyArrays()[keyOf(sheet, row, col)]; legacy {
				return ""
			}
			f := e.formulaNow(sheet, row, col)
			if strings.Contains(f, "[") {
				f = formula.QualifyTable(f, t.name)
			}
			return f
		})
		if len(set) != 0 {
			part, _, err := e.settle(i)
			if err != nil {
				return err
			}
			part.xml = set.in(part.xml)
		}
	}
	return nil
}

type enteredColumns map[int]string

// enteredColumns finds a formula given to every data cell of a column,
// written for its first row as in filledAlike. A partial fill is an
// exception, even when all the other cells already hold that formula.
func (t tableNow) enteredColumns(entry func(row, col int) string) enteredColumns {
	first, last := t.ref.R1+t.headers, t.ref.R2-t.totals
	var set enteredColumns
	for i := range t.columns {
		col := t.ref.C1 + i
		if first > last || col > t.ref.C2 {
			break
		}
		f := entry(first, col)
		if f == "" {
			continue
		}
		key := formula.PatternKey(f, first, col)
		for row := first + 1; row <= last; row++ {
			if g := entry(row, col); g == "" || formula.PatternKey(g, row, col) != key {
				f = ""
				break
			}
		}
		if f != "" {
			if set == nil {
				set = enteredColumns{}
			}
			set[i] = f
		}
	}
	return set
}

func (set enteredColumns) in(data []byte) []byte {
	if len(set) == 0 {
		return data
	}
	i := -1
	return tableColumnElem.ReplaceAllFunc(data, func(el []byte) []byte {
		i++
		if text := set[i]; text != "" {
			return []byte(setCalculated(string(el), text))
		}
		return el
	})
}

// setCalculated puts the calculated formula before the column's total
// formula and extensions, keeping the column's other children and attributes.
func setCalculated(el, text string) string {
	tag, rest := splitTag(el)
	add := "<calculatedColumnFormula>" + string(xmlEscape(formula.ToFile(text))) + "</calculatedColumnFormula>"
	if strings.HasSuffix(tag, "/>") {
		return strings.TrimSuffix(tag, "/>") + ">" + add + "</tableColumn>"
	}
	return tag + add + calculatedFormula.ReplaceAllString(rest, "")
}

// tableParts plans the parts separately from the cells. A held edit that
// changes a part cannot take the shortcut that keeps only typed cells.
func (s *StreamEditor) tableParts() map[string][]byte {
	parts := map[string][]byte{}
	rw := s.rangeRewrites()
	for _, t := range s.tables {
		data := t.xml
		if len(rw) > 0 {
			if b, ok := tablePartNow(t, rw); ok {
				data = b
			}
		}
		if edits := s.edits[strings.ToLower(t.sheet)]; len(edits) > 0 && !s.laysOut {
			if tn, ok := t.now(rw); ok {
				data = tn.enteredColumns(func(row, col int) string {
					if c := edits[[2]int{row, col}]; c != nil && c.v.Entered {
						return c.v.Formula
					}
					return ""
				}).in(data)
			}
		}
		if !bytes.Equal(data, t.xml) {
			parts[strings.ToLower(t.part)] = data
		}
	}
	if s.filtered != nil && s.filtered.part != "" {
		parts[strings.ToLower(s.filtered.part)] = s.filtered.table
	}
	return parts
}
