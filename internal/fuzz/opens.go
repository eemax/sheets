package fuzz

import (
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// checkOpens is the invariant opens: nothing in a saved file is what Excel
// was seen to refuse a file for.
func checkOpens(data []byte) []violation {
	rs, err := xlsx.Refusals(data)
	if err != nil {
		return []violation{{"opens", err.Error()}}
	}
	var out []violation
	for _, r := range rs {
		out = append(out, violation{"opens", "Excel will not open it: " + r.String()})
	}
	return out
}

// checkSpills is the invariant spill: where a dynamic array shows #SPILL!,
// something a person can see stands in its way: a value, a formula, merged
// cells, an Excel table or the sheet's edge; and none fills cells of a table. An array whose size the engine cannot tell is
// not judged. It counts the arrays judged.
func checkSpills(wb *grid.Workbook) (judged int, out []violation) {
	var eng *engine.Engine
	for _, s := range wb.Sheets {
		for _, sp := range s.Spills {
			at := s.At(sp.R1, sp.C1)
			inTable := func(rg grid.Range) bool {
				return slices.ContainsFunc(s.Tables, func(t grid.NamedTable) bool { return !t.Range.Intersect(rg).Empty() })
			}
			if sp.Rows()*sp.Cols() > 1 && inTable(sp) && at != nil {
				out = append(out, violation{"spill", fmt.Sprintf("%s: =%s fills cells of an Excel table, where Excel shows #SPILL!", grid.FormatRef(s.Name, sp), at.Formula)})
			}
			if sp.Rows()*sp.Cols() != 1 || at == nil || at.Kind != grid.Error || at.Text != engine.ErrSpill || at.Pending {
				continue
			}
			if eng == nil {
				b := storedBook{wb}
				eng = engine.New(b)
				// Every other formula is taken at the result stored.
				eng.Override = func(sheet string, row, col int) (engine.Value, bool) {
					v, f := b.Cell(sheet, row, col)
					return v, f != ""
				}
			}
			eng.Eval(s.Name, sp.R1, sp.C1, at.Formula)
			a, ok := eng.ArrayOf(s.Name, sp.R1, sp.C1)
			eng.Reset()
			if !ok || a == nil {
				continue
			}
			if v := a.At(0, 0); v.Kind == engine.Error && v.Str == engine.ErrSpill {
				continue // another array's error, read through a reference
			}
			judged++
			want := grid.Range{R1: sp.R1, C1: sp.C1, R2: sp.R1 + a.Rows - 1, C2: sp.C1 + a.Cols - 1}
			blocked := want.R2 > grid.MaxRows || want.C2 > grid.MaxCols ||
				a.Rows*a.Cols > 1 && (inTable(want) || slices.ContainsFunc(s.Merges, func(m grid.Range) bool { return !m.Intersect(want).Empty() }))
			s.Each(want, func(r, c int, cell *grid.Cell) {
				if (r != sp.R1 || c != sp.C1) && (cell.Formula != "" || cell.Kind != grid.Text || cell.Text != "") {
					blocked = true
				}
			})
			if !blocked {
				out = append(out, violation{"spill", fmt.Sprintf("%s: =%s shows #SPILL!, and nothing seen stands in its way over %s",
					grid.FormatRef(s.Name, sp), at.Formula, want)})
			}
		}
	}
	return judged, out
}

// storedBook is a workbook as the engine reads it, by its stored results.
type storedBook struct{ wb *grid.Workbook }

func (b storedBook) Cell(sheet string, row, col int) (engine.Value, string) {
	s := b.wb.Sheet(sheet)
	if s == nil {
		return engine.Value{}, ""
	}
	c := s.Get(row, col)
	switch c.Kind {
	case grid.Number:
		return engine.Value{Kind: engine.Number, Num: c.Num}, c.Formula
	case grid.Text:
		return engine.Value{Kind: engine.Text, Str: c.Text}, c.Formula
	case grid.Bool:
		return engine.Value{Kind: engine.Bool, Bool: c.Bool}, c.Formula
	case grid.Error:
		return engine.Value{Kind: engine.Error, Str: c.Text}, c.Formula
	}
	return engine.Value{}, c.Formula
}

// ArrayAt says which cells an array holds, without which the engine reads
// the first value alone.
func (b storedBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	s := b.wb.Sheet(sheet)
	if s == nil {
		return 0, 0, engine.Area{}, false
	}
	for _, a := range slices.Concat(s.Arrays, s.Spills) {
		if a.Contains(row, col) {
			return a.R1, a.C1, engine.Area{R1: a.R1, C1: a.C1, R2: a.R2, C2: a.C2}, true
		}
	}
	return 0, 0, engine.Area{}, false
}

func (b storedBook) Extent(sheet string) (int, int, bool) {
	s := b.wb.Sheet(sheet)
	if s == nil {
		return 0, 0, false
	}
	u := s.Used()
	return max(u.R2, 0), max(u.C2, 0), true
}

func (b storedBook) Start(sheet string) (int, int) {
	if s := b.wb.Sheet(sheet); s != nil {
		u := s.Used()
		return u.R1, u.C1
	}
	return 1, 1
}

func (b storedBook) Name(name, sheet string) (string, bool) {
	global, ok := "", false
	for _, n := range b.wb.Names {
		switch {
		case !strings.EqualFold(n.Name, name):
		case n.Scope == "":
			global, ok = strings.TrimPrefix(n.Ref, "="), true
		case strings.EqualFold(n.Scope, sheet):
			return strings.TrimPrefix(n.Ref, "="), true
		}
	}
	return global, ok
}
