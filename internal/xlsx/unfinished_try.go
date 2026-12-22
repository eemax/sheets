package xlsx

import (
	"bytes"
	"fmt"
	"html"
	"slices"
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
	eng := engine.New(linesEngine{f: f})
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
type linesEngine struct {
	f     *finisher
	names map[string]string // those that are to read something else, by nameKey
}

func nameKey(sheet, name string) string { return strings.ToLower(sheet + "!" + name) }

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
			return l.reads(fe), true
		}
		if fe.Sheet == "" {
			ref, ok = l.reads(fe), true
		}
	}
	return ref, ok
}

func (l linesEngine) reads(fe Feature) string {
	if to, ok := l.names[nameKey(fe.Sheet, fe.Where)]; ok {
		return strings.TrimPrefix(to, "=")
	}
	return strings.TrimPrefix(fe.What, "=")
}

// typedSo is a formula as it is to be typed to go on being what it is: a plain
// one that takes one value of several has the @ Excel shows (without it, it
// would spill).
func (f *finisher) typedSo(s *sheetLines, row, col int, text string) string {
	if s.isArray(row, col) {
		return formula.ShowAt(text)
	}
	return engine.WithAt(text, func(name string) (string, bool) { return linesEngine{f: f}.Name(name, s.name) })
}

// grownName is a name whose list has new lines after it, what it is to read,
// and what says so.
type grownName struct {
	name, sheet, to, what string
	cmd                   []string
	cells                 int    // that it is to read
	holds                 string // an error the new lines hold
}

// triedNames is how many formulas that use the names are worked out, reading
// so many cells between them.
const triedNames, triedReads = 400, 20 * triedCells

// sayNames names those that miss lines. A name is used by formulas elsewhere:
// one that would show an error with the name taken on is said, with no
// command, and names that one formula pairs are taken on together.
func (f *finisher) sayNames(names []grownName) {
	if len(names) == 0 {
		return
	}
	type use struct {
		sheet    string
		row, col int
		text     string
		of       map[int]bool
	}
	var uses []use
	seen := map[string]bool{}
	for _, sheet := range f.now.names() {
		s := f.now.sheet(sheet)
		if s == nil {
			continue
		}
		has := func(text []byte) bool {
			low := bytes.ToLower(text)
			return slices.ContainsFunc(names, func(n grownName) bool {
				return bytes.Contains(low, []byte(html.EscapeString(strings.ToLower(n.name))))
			})
		}
		if !has(s.b) {
			continue
		}
		s.eachUse(has, func(row, col int, text string) {
			key, _ := formula.Pattern(text, row, col)
			if len(uses) >= triedNames || seen[sheet+"!"+key] {
				return
			}
			u := use{s.name, row, col, text, map[int]bool{}}
			d := formula.DepsOf(text)
			for i, n := range names {
				if slices.ContainsFunc(d.Names, func(x string) bool { return strings.EqualFold(x[strings.LastIndex(x, "!")+1:], n.name) }) {
					u.of[i] = true
				}
			}
			if seen[sheet+"!"+key] = true; len(u.of) > 0 {
				uses = append(uses, u)
			}
		})
	}
	// shows is the error a use would show with these names taken on.
	shows := func(u use, on func(i int) bool) string {
		to := map[string]string{}
		for i, n := range names {
			if on(i) {
				to[nameKey(n.sheet, n.name)] = n.to
			}
		}
		eng := engine.New(linesEngine{f, to})
		eng.Date1904 = f.now.epoch != 0
		y := errorOf(eng.Eval(u.sheet, u.row, u.col, u.text))
		if y == engine.ErrUnsupported || y == engine.ErrCycle {
			return ""
		}
		return y
	}
	with := make([]int, len(names)) // those taken on together have one number
	for i := range with {
		with[i] = i
	}
	var tried []use
	cells := 0
	for _, u := range uses {
		for i := range u.of {
			cells += names[i].cells
		}
		if cells > triedReads {
			break
		}
		if shows(u, func(int) bool { return false }) != "" {
			continue
		}
		tried = append(tried, u)
		for i := range names {
			if !u.of[i] || len(u.of) == 1 || shows(u, func(k int) bool { return k == i }) == "" {
				continue
			}
			for k := range u.of {
				for j, old := 0, with[k]; j < len(with); j++ {
					if with[j] == old {
						with[j] = with[i]
					}
				}
			}
		}
	}
	for i := range names {
		if with[i] < 0 {
			continue
		}
		g := with[i]
		u, why := Unfinished{}, ""
		for _, t := range tried {
			if y := shows(t, func(k int) bool { return with[k] == g }); y != "" {
				why = fmt.Sprintf("; with them %s, which uses it, would show %s", grid.FormatRef(t.sheet, grid.Range{R1: t.row, C1: t.col, R2: t.row, C2: t.col}), y)
				break
			}
		}
		for k, n := range names {
			if with[k] != g {
				continue
			}
			if with[k] = -1; why == "" && cells > triedReads && n.holds != "" {
				why = ", and they hold " + n.holds
			}
			if why != "" {
				f.Check = append(f.Check, n.what+why)
				continue
			}
			if u.What != "" {
				u.What += "; "
			}
			u.What += n.what
			u.Commands = append(u.Commands, n.cmd)
		}
		if why == "" {
			f.Left = append(f.Left, u)
		}
	}
}
