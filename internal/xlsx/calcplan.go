package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A calculation plan sets the engine up for a workbook's formulas:
//
//   - Formulas with table references are computed in translated form
//     (formula.ExpandTables), with the table's cells.
//   - A formula it cannot compute even so, whose stored result holds (it
//     is not being recomputed), is taken at that result: what reads it
//     can then be computed, from Excel's own answer. So is one that reads
//     another workbook, which the engine can only answer from the values
//     the file keeps of it (see external.go).
type calcPlan struct {
	// read are the formulas the calculation takes in, computed or frozen,
	// where they are not all of the workbook's.
	read   []*formulaAt
	frozen map[*formulaAt]bool
	// freezes tells whether a formula not in frozen is to be, when it is
	// come to; nil when frozen has them all.
	freezes func(f *formulaAt) bool
	// frozenNow says it of every formula, in place of both; nil where it does not.
	frozenNow func(f *formulaAt) bool
	// veto are formulas the engine is not to be trusted with here, and
	// why.
	veto map[*formulaAt]string
	// kept are formulas whose result, out of date when the file was opened,
	// stays where it cannot be known (see keepLinked).
	kept func(f *formulaAt) bool
	// native computes aggregates of long ranges incrementally (see
	// nativeAggregates).
	native func(j *judge, f *formulaAt) (grid.Cell, bool)
}

func (p *calcPlan) keeps(f *formulaAt) bool { return p.kept != nil && p.kept(f) }

// calcText is the text the engine is to compute for f; what a name stands
// for (Tb[Net] in one is all the column's cells) when f is on no sheet.
func (rs *resolver) calcText(f *formulaAt) string {
	text := f.text
	if rs.usesTables(text) {
		if rs.renames != nil {
			text = rs.renames(text, f.sheet, f.row, f.col)
		}
		tables := make([]formula.Table, len(rs.tables))
		for i, t := range rs.tables {
			tables[i] = t.formulaTable()
		}
		if t, ok := formula.ExpandTables(text, f.sheet, f.row, f.col, tables, f.sheet == "" || rs.arrays[keyOf(f.sheet, f.row, f.col)]); ok {
			text = t
		}
	}
	return text
}

// placeNames gives the names that stand for cells of a table those cells, and
// notes what is asked of all names: the last step of making a resolver.
func (rs *resolver) placeNames() {
	for _, defs := range rs.names {
		for i := range defs {
			text := rs.calcText(&formulaAt{text: defs[i].text})
			defs[i].text = text
			rs.links = rs.links || strings.Contains(text, "[")
			rs.spills = rs.spills || maySpill(text)
			if !rs.sums {
				up := strings.ToUpper(text)
				rs.sums = strings.Contains(up, "SUBTOTAL") || strings.Contains(up, "AGGREGATE")
			}
		}
	}
}

// usesTables tells whether a formula names an Excel table.
func (rs *resolver) usesTables(text string) bool {
	if len(rs.tables) == 0 {
		return false
	}
	if !strings.Contains(text, "[") {
		// A table named alone (=SUM(Sales)): its name must be in the text.
		named := false
		upper := strings.ToUpper(text)
		for _, t := range rs.tables {
			named = named || strings.Contains(upper, strings.ToUpper(t.name))
		}
		if !named {
			return false
		}
	}
	d := formula.DepsOf(text)
	if len(d.Tables) > 0 {
		return true
	}
	for _, n := range d.Names {
		if rs.table(n) != nil {
			return true
		}
	}
	return false
}

func (rs *resolver) table(name string) *tableNow {
	for i := range rs.tables {
		if strings.EqualFold(rs.tables[i].name, name) {
			return &rs.tables[i]
		}
	}
	return nil
}

// newPlan works out the plan for fs; fresh are the formulas being
// recomputed, whose stored results do not hold.
func newPlan(fs []*formulaAt, rs *resolver, fresh map[*formulaAt]bool) calcPlan {
	for _, f := range fs {
		if f.calc == "" {
			f.calc = rs.calcText(f)
		}
	}
	return calcPlan{frozen: map[*formulaAt]bool{}, freezes: func(f *formulaAt) bool {
		if fresh[f] || f.pending || !freezable(f.stored) {
			return false
		}
		ok, _ := computable(f.calc, rs, f.sheet)
		return !ok || rs.linked(f.calc, f.sheet)
	}}
}

// freezable tells whether a stored result can stand in for its formula: a
// value, or an error.
func freezable(v grid.Cell) bool {
	return v.Kind != grid.Empty
}
