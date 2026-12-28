package xlsx

import (
	"fmt"
	"slices"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// Replacement is one cell replace changed.
type Replacement struct {
	Ref string `json:"ref"`
	Old string `json:"old"`
	New string `json:"new"`
}

func inRange(rgs []grid.Range, row, col int) bool {
	return slices.ContainsFunc(rgs, func(rg grid.Range) bool { return rg.Contains(row, col) })
}

// Replace runs fn over the cells of a sheet (r limits it; every sheet when
// sheet is ""), as Excel's Replace does: each value as it reads (ISO dates,
// 12%), and with formulas set, each formula's text as
// Excel shows it (=SUM(B2:B9), =@B2:B9*2). Where fn
// changes the text, the cell is set to it as typed input, so "12" becomes a
// number; a value that comes to start with = stays text, unless formulas
// are being replaced. Formulas' results and the results of dynamic arrays
// are not values of their own and are left alone. A plain formula stays plain
// where its new text is shown for a plain one.
func (e *Editor) Replace(sheet string, r *grid.Range, fn func(string) (string, bool), formulas bool) ([]Replacement, []string, error) {
	if err := e.asSaved(); err != nil {
		return nil, nil, err
	}
	var sheets []*grid.Sheet
	if sheet == "" {
		sheets = e.wb.Sheets
	} else {
		name, err := e.sheetName(sheet)
		if err != nil {
			return nil, nil, err
		}
		sheets = []*grid.Sheet{e.wb.Sheet(name)}
	}
	var out []Replacement
	var unknown []string
	for _, s := range sheets {
		if s == nil {
			continue
		}
		area := s.Used()
		if r != nil {
			area = area.Intersect(*r)
		}
		if area.Empty() {
			continue
		}
		var protected []grid.Range
		if sheet == "" {
			for _, pv := range s.Pivots {
				at, ok := pivotNow(s.Name, pv, e.patches.follow[s.Name])
				if !ok || at.cells.R1 == 0 {
					e.warnings = append(e.warnings, fmt.Sprintf("skipped sheet %s because the location of pivot table %s is unknown", s.Name, pv.Name))
					protected = []grid.Range{area}
					break
				}
				protected = append(protected, at.cells)
				e.warnings = append(e.warnings, "skipped "+at.String())
			}
		}
		ghost := ghosts(e.spillsOn(s.Name))
		headers := map[[2]int]string{} // header cells of Excel tables
		for _, t := range e.tablesOn(s.Name) {
			if t.headers > 0 {
				for c := t.ref.C1; c <= t.ref.C2; c++ {
					headers[[2]int{t.ref.R1, c}] = t.name
				}
			}
		}
		type change struct {
			row, col int
			v        input.Value
			rep      Replacement
			payload  *cellPayload
		}
		var todo []change
		var err error
		s.Each(area, func(row, col int, c *grid.Cell) {
			if err != nil {
				return
			}
			if inRange(protected, row, col) {
				return
			}
			if _, hidden, _ := hiddenIn(s.Merges, row, col); hidden {
				return // not shown: Excel's Replace passes it by
			}
			old := ""
			switch {
			case c.Formula != "":
				if !formulas {
					if c.Pending && e.wb.Value(s, row, col).Pending {
						unknown = append(unknown, grid.QuoteSheet(s.Name)+"!"+grid.CellName(row, col))
					}
					return
				}
				old = "=" + engine.Shown(e.wb, s, row, col)
			case ghost(row, col):
				return
			case c.Pending:
				err = fmt.Errorf("%s!%s: cannot replace an unreadable value", grid.QuoteSheet(s.Name), grid.CellName(row, col))
				return
			default:
				old = grid.Display(c, e.wb.FormatOf(c), e.wb.Date1904)
			}
			text, ok := fn(old)
			if !ok || text == old {
				return
			}
			if c.Formula == "" {
				if err = e.checkRewrite(s.Name, row, col, "replace"); err != nil {
					return
				}
			}
			v := input.Parse(text, false)
			if v.Formula != "" && !formulas {
				v = input.Value{Kind: grid.Text, Text: text}
			}
			if c.Formula != "" && v.Formula != "" && !inRange(s.Arrays, row, col) {
				v.Plain = engine.ShownPlain(v.Formula, e.wb.Defined(s.Name))
			}
			ref := grid.FormatRef(s.Name, grid.Range{R1: row, C1: col, R2: row, C2: col})
			if t, ok := headers[[2]int{row, col}]; ok && (v.IsEmpty() || v.Formula != "") {
				err = fmt.Errorf("%s is a column name of Excel table %q, which cannot be empty or a formula", ref, t)
				return
			}
			var payload *cellPayload
			if c.Formula != "" && v.Formula != "" {
				payload, err = e.payloadAt(s.Name, row, col)
				if err != nil {
					return
				}
			}
			todo = append(todo, change{row, col, v, Replacement{Ref: ref, Old: old, New: text}, payload})
		})
		if err != nil {
			return nil, nil, err
		}
		for _, ch := range todo {
			if rg, ok := e.legacyArrays()[keyOf(s.Name, ch.row, ch.col)]; ok && ch.v.Formula != "" {
				// An array formula's text replaced: still an array, over
				// its range.
				if err := e.SetArray(s.Name, rg, ch.v.Formula); err != nil {
					return nil, nil, err
				}
			} else if err := e.Set(s.Name, ch.row, ch.col, ch.v); err != nil {
				return nil, nil, err
			}
			if ch.payload != nil {
				if err := ch.payload.place(e, s.Name, ch.row, ch.col); err != nil {
					return nil, nil, err
				}
			}
			out = append(out, ch.rep)
		}
	}
	if len(unknown) > 0 {
		e.warnings = append(e.warnings, fmt.Sprintf("replace leaves formula results alone, including %d with unknown values: %s", len(unknown), listOf(unknown, 5)))
	}
	return out, unknown, nil
}
