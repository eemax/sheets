package xlsx

import (
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// A formula is tried with the new lines in it before a command says to write
// it so: one that would show an error then is said with no command.

// triedCells is how many cells a formula may read to be worked out; one that
// reads more is judged by the ranges it pairs and what the new lines hold.
const triedCells = 20000

// breaks says why a formula would show an error with the new lines in it, ""
// when it would not.
func (f *finisher) breaks(r reader) string {
	was, now := f.now.sheet(r.sheet).formulaAt(r.row, r.col), formula.ToFile(r.now)
	ranges := func(text string) (out []formula.CellRange, cells int) {
		formula.MapRanges(text, r.sheet, func(x formula.CellRange) grid.Range {
			out, cells = append(out, x), cells+x.Rows()*x.Cols()
			return x.Range
		})
		return out, cells
	}
	before, _ := ranges(was)
	after, cells := ranges(now)
	// A range as long as one that grew, and not grown with it, no longer
	// pairs with it.
	long := func(x formula.CellRange) [2]bool { return [2]bool{x.Rows() > 1, x.Cols() > 1} }
	size := func(x formula.CellRange) int { return max(x.Rows(), x.Cols()) }
	if len(before) == len(after) {
		for i, x := range after {
			if x.Range == before[i].Range {
				continue
			}
			for j, y := range after {
				if y.Range == before[j].Range && long(y) == long(before[i]) && size(y) == size(before[i]) {
					return "which pairs them with " + grid.FormatRef(y.Sheet, y.Range) + ", as long as they were: both have to grow, or it is an error"
				}
			}
			if s := f.now.sheet(x.Sheet); s != nil {
				if err := newError(s, before[i].Range, x.Range); err != "" {
					return "and they hold " + err + ", which it would show"
				}
			}
		}
	}
	if cells > triedCells {
		return ""
	}
	eng := engine.New(linesEngine{f})
	eng.Date1904 = f.now.epoch != 0
	x, y := errorOf(eng.Eval(r.sheet, r.row, r.col, was)), errorOf(eng.Eval(r.sheet, r.row, r.col, now))
	if y == "" || y == engine.ErrUnsupported || y == engine.ErrCycle || x != "" {
		return ""
	}
	return "which would show " + y + " with them"
}

// newError is an error in the cells a range takes in.
func newError(s *sheetLines, was, now grid.Range) string {
	for _, x := range subtract(now, was) {
		for row := x.R1; row <= min(x.R2, x.R1+1000); row++ {
			for col := x.C1; col <= min(x.C2, x.C1+100); col++ {
				if c := s.cell(row, col); c.kind == grid.Error {
					return c.text
				}
			}
		}
	}
	return ""
}

// errorOf is the error a value is, or has in it.
func errorOf(v engine.Value) string {
	if v.Kind == engine.Error {
		return v.Str
	}
	if v.Kind == engine.Array && v.Arr != nil {
		for _, x := range v.Arr.V {
			if x.Kind == engine.Error {
				return x.Str
			}
		}
	}
	return ""
}

// linesEngine is the file now as the engine reads a workbook: each cell by the
// result the file has for it.
type linesEngine struct{ f *finisher }

func (l linesEngine) Cell(sheet string, row, col int) (engine.Value, string) {
	s := l.f.now.sheet(sheet)
	if s == nil {
		return engine.Value{}, ""
	}
	c := s.cell(row, col)
	if c.kind == grid.Empty && c.formula != "" {
		return engine.Unknown("its result is not in the file"), ""
	}
	return cellToCalc(grid.Cell{Kind: c.kind, Text: c.text, Num: c.num, Bool: c.num != 0}), ""
}

func (l linesEngine) Extent(sheet string) (rows, cols int, ok bool) {
	s := l.f.now.sheet(sheet)
	if s == nil {
		return 0, 0, false
	}
	return s.final, 256, true
}

func (l linesEngine) Name(name, sheet string) (string, bool) {
	ref, ok := "", false
	for _, fe := range l.f.fs {
		if fe.Kind != FeatureName || !strings.EqualFold(fe.Where, name) {
			continue
		}
		if fe.Sheet != "" && strings.EqualFold(fe.Sheet, sheet) {
			return strings.TrimPrefix(fe.What, "="), true
		}
		if fe.Sheet == "" {
			ref, ok = strings.TrimPrefix(fe.What, "="), true
		}
	}
	return ref, ok
}
