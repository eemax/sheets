package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/grid"
)

// gridBook lets the formula engine read a workbook as sheets parsed it.
// text, when set, gives the text the engine computes for a formula (table
// references translated into cells, say).
type gridBook struct {
	// The provisional file of an edit can still have the old table parts.
	rs *resolver
	// The provisional file used while editing has no matching stamp.
	// For INDIRECT and other dynamic reads, use the original table
	// results except where this edit reached the table.
	tableSource *grid.Workbook
	invalid     map[string][]grid.Range
	wb          *grid.Workbook
	text        func(sheet string, row, col int, formula string) string
}

func (b *gridBook) ExternalCell(book int, sheet string, row, col int) (engine.Value, bool) {
	return keptValues{b.wb.Linked}.ExternalCell(book, sheet, row, col)
}

func (b *gridBook) ExternalExtent(book int, sheet string) (int, int, bool) {
	return keptValues{b.wb.Linked}.ExternalExtent(book, sheet)
}

func (b *gridBook) sheet(name string) *grid.Sheet {
	if s := b.wb.Sheet(name); s != nil {
		return s
	}
	for _, s := range b.wb.Sheets {
		if strings.EqualFold(s.Name, name) {
			return s
		}
	}
	return nil
}

func (b *gridBook) Cell(sheet string, row, col int) (engine.Value, string) {
	s := b.sheet(sheet)
	if s == nil {
		return engine.Value{}, ""
	}
	c := s.Get(row, col)
	if b.tableSource != nil {
		for _, rg := range b.invalid[strings.ToLower(sheet)] {
			if rg.Contains(row, col) {
				return engine.Unknown(tableRead(s.Name, row, col)), ""
			}
		}
		if old := b.tableSource.Sheet(s.Name); old != nil {
			if _, yes := old.WhatIfAt(row, col); yes {
				c = old.Get(row, col)
			}
		}
	}
	f := c.Formula
	if f != "" && b.text != nil {
		f = b.text(s.Name, row, col, f)
	}
	if c.Pending {
		if f == "" { // who reads it cannot be told either
			if _, in := s.WhatIfAt(row, col); in {
				return engine.Unknown(tableRead(s.Name, row, col)), ""
			}
			return cellToCalc(c), ""
		}
		return engine.Value{}, f
	}
	return cellToCalc(c), f
}

func (b *gridBook) Extent(sheet string) (int, int, bool) {
	s := b.sheet(sheet)
	if s == nil {
		return 0, 0, false
	}
	u := s.Used()
	return max(u.R2, 0), max(u.C2, 0), true
}

// HasSheet is there for a reference that only asks whether there is such a sheet.
func (b *gridBook) HasSheet(sheet string) bool { return b.sheet(sheet) != nil }

// Start is the first row and column a sheet uses.
func (b *gridBook) Start(sheet string) (int, int) {
	s := b.sheet(sheet)
	if s == nil {
		return 1, 1
	}
	u := s.Used()
	return u.R1, u.C1
}

func (b *gridBook) RowHidden(sheet string, row int) bool {
	s := b.sheet(sheet)
	return s != nil && s.RowHidden(row)
}

func (b *gridBook) Filtered(sheet string) bool {
	s := b.sheet(sheet)
	return s != nil && s.Filtered()
}

func (b *gridBook) Name(name, sheet string) (string, bool) {
	stands := func(n *grid.DefinedName) string {
		f := strings.TrimPrefix(n.Ref, "=")
		if b.text != nil {
			f = b.text("", 0, 0, f) // a table's cells
		}
		return f
	}
	var global *grid.DefinedName
	for i := range b.wb.Names {
		n := &b.wb.Names[i]
		if !strings.EqualFold(n.Name, name) {
			continue
		}
		if n.Scope != "" && strings.EqualFold(n.Scope, sheet) {
			return stands(n), true
		}
		if n.Scope == "" {
			global = n
		}
	}
	if global != nil {
		return stands(global), true
	}
	return "", false
}

func (b *gridBook) ArrayAt(sheet string, row, col int) (int, int, engine.Area, bool) {
	s := b.sheet(sheet)
	if s == nil {
		return 0, 0, engine.Area{}, false
	}
	if a, ok := s.ArrayAt(row, col); ok {
		return a.R1, a.C1, engine.Area{R1: a.R1, C1: a.C1, R2: a.R2, C2: a.C2}, true
	}
	return 0, 0, engine.Area{}, false
}

func (b *gridBook) arraysIn(sheet string) []grid.Range {
	if s := b.sheet(sheet); s != nil {
		return s.Arrays
	}
	return nil
}

// arraysBook is a calculation workbook that lists a sheet's array formulas.
type arraysBook interface {
	arraysIn(sheet string) []grid.Range
}

// cellToCalc is a cell's value for the engine.
func cellToCalc(c grid.Cell) engine.Value {
	switch c.Kind {
	case grid.Number:
		return engine.Value{Kind: engine.Number, Num: c.Num}
	case grid.Text:
		return engine.Value{Kind: engine.Text, Str: c.Text}
	case grid.Bool:
		return engine.Value{Kind: engine.Bool, Bool: c.Bool}
	case grid.Picture:
		return engine.Unknown("it reads a picture in a cell")
	case grid.Error:
		return engine.Value{Kind: engine.Error, Str: c.Text}
	}
	if c.Pending && c.Formula == "" { // it holds what cannot be told, and so does who reads it
		return engine.Unknown("it reads a cell whose value cannot be read")
	}
	return engine.Value{}
}

// calcToCell is an engine value as a cell holds it.
func calcToCell(v engine.Value) grid.Cell {
	switch v.Kind {
	case engine.Number:
		return grid.Cell{Kind: grid.Number, Num: v.Num}
	case engine.Text:
		return grid.Cell{Kind: grid.Text, Text: v.Str}
	case engine.Bool:
		return grid.Cell{Kind: grid.Bool, Bool: v.Bool}
	case engine.Error:
		return grid.Cell{Kind: grid.Error, Text: v.Str}
	}
	return grid.Cell{}
}

// Use the sparse path for large rectangles. Small or growing ranges
// benefit from the incremental column scans, particularly in dense books.
func largeArea(r grid.Range) bool {
	return !r.Empty() && int64(r.Rows())*int64(r.Cols()) >= 1<<20
}

func (b *gridBook) EachPresent(sheet string, a engine.Area, visit func(int, int) bool) bool {
	rg := grid.Range(a)
	if !largeArea(rg) {
		return false
	}
	sh := b.sheet(sheet)
	if sh == nil || b.tableSource != nil {
		return false
	}
	for _, areas := range [][]grid.Range{sh.Arrays, sh.Spills, sh.WhatIf} {
		for _, x := range areas {
			if !x.Intersect(rg).Empty() {
				return false
			}
		}
	}
	more := true
	sh.Each(rg, func(r, c int, _ *grid.Cell) {
		if more {
			more = visit(r, c)
		}
	})
	return true
}

// tableReadFrom gives the same headings and row counts to INDIRECT and
// direct references, including tables with their header row turned off.
func tableReadFrom(sheet string, t grid.NamedTable) tableNow {
	tn := tableNow{name: t.Name, sheet: sheet, ref: t.Range, totals: t.Totals, columns: t.Columns}
	if !t.Headless {
		tn.headers = 1
	}
	return tn
}

func (b *gridBook) TableRef(text, sheet string, row, col int) (string, engine.Area, bool) {
	if b.rs != nil {
		return b.rs.tableRef(text, sheet, row, col)
	}
	for _, sh := range b.wb.Sheets {
		for _, t := range sh.Tables {
			if rg, ok := tableReadFrom(sh.Name, t).formulaTable().Indirect(text, sheet, row, col); ok {
				return sh.Name, engine.Area(rg), true
			}
		}
	}
	return "", engine.Area{}, false
}

func (b *cellsBook) TableRef(text, sheet string, row, col int) (string, engine.Area, bool) {
	return b.rs.tableRef(text, sheet, row, col)
}

func (rs *resolver) tableRef(text, sheet string, row, col int) (string, engine.Area, bool) {
	for _, t := range rs.tables {
		if rg, ok := t.formulaTable().Indirect(text, sheet, row, col); ok {
			return t.sheet, engine.Area(rg), true
		}
	}
	return "", engine.Area{}, false
}
