package sheets

import (
	"cmp"
	"encoding/json"
	"fmt"
	"reflect"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A Place is a cell, by sheet, row and column, both from 1. With Col 0 it is a
// whole row, with Row 0 a whole column, and with neither the sheet itself.
type Place struct {
	Sheet    string
	Row, Col int
}

// String gives the place as a formula would: Sheet1!B2, 'Net prices'!4:4.
func (p Place) String() string { return p.area().String() }

func (p Place) area() Area {
	a := Area{p.Sheet, p.Row, p.Col, p.Row, p.Col}
	if p.Row == 0 {
		a.Row1, a.Row2 = 1, MaxRows
	}
	if p.Col == 0 {
		a.Col1, a.Col2 = 1, MaxCols
	}
	return a
}

// The size of a sheet, as Excel has it.
const (
	MaxRows = grid.MaxRows
	MaxCols = grid.MaxCols
)

// An Area is a block of cells: rows Row1 to Row2 and columns Col1 to Col2,
// those included. All of a column's rows, or a row's columns, are 1 to MaxRows
// and 1 to MaxCols.
type Area struct {
	Sheet                  string
	Row1, Col1, Row2, Col2 int
}

func areaOf(sheet string, r grid.Range) Area { return Area{sheet, r.R1, r.C1, r.R2, r.C2} }

func (a Area) cells() grid.Range {
	return grid.Range{R1: a.Row1, C1: a.Col1, R2: a.Row2, C2: a.Col2}
}

// String gives the area as a formula would: Sheet1!B2:C9.
func (a Area) String() string {
	quoted := strings.TrimSuffix(grid.FormatRef(a.Sheet, grid.Range{R1: 1, C1: 1, R2: 1, C2: 1}), "A1")
	r := a.cells()
	switch {
	case r.R1 <= 1 && r.R2 >= MaxRows && r.C1 <= 1 && r.C2 >= MaxCols:
		return a.Sheet
	case r.R1 <= 1 && r.R2 >= MaxRows:
		return quoted + grid.ColName(r.C1) + ":" + grid.ColName(r.C2)
	case r.C1 <= 1 && r.C2 >= MaxCols:
		return fmt.Sprintf("%s%d:%d", quoted, r.R1, r.R2)
	}
	return grid.FormatRef(a.Sheet, r)
}

// Has tells whether a cell lies in the area.
func (a Area) Has(p Place) bool {
	return strings.EqualFold(a.Sheet, p.Sheet) && a.cells().Contains(p.Row, p.Col)
}

// A Way tells where every cell of a workbook went, from one version of it to
// another: rows and columns put in or taken out, cells moved, rows sorted,
// sheets made, renamed and deleted. A Change has one, Back turns it round, and
// Then joins two. The zero Way is that of a change that moved nothing.
//
// A Way can be kept as JSON, with a history a program writes down.
type Way struct{ steps []step }

// step is one move of cells: exactly one of the kinds below.
type step struct {
	Lines  *lineStep  `json:"lines,omitempty"`
	Moved  *moveStep  `json:"moved,omitempty"`
	Sorted *sortStep  `json:"sorted,omitempty"`
	Sheet  *sheetStep `json:"sheet,omitempty"`
	Put    *putStep   `json:"put,omitempty"`
	Both   *bothStep  `json:"both,omitempty"`
}

// lineStep: N rows or columns put in before At (N > 0), or -N taken out from
// At on. Within From to To of the other direction alone, when To is given: a
// table that grew pushes only the cells beside or below it.
type lineStep struct {
	Sheet string `json:"sheet"`
	Cols  bool   `json:"cols,omitempty"`
	At    int    `json:"at"`
	N     int    `json:"n"`
	From  int    `json:"from,omitempty"`
	To    int    `json:"to,omitempty"`
}

// moveStep: a block cut, and pasted Down rows and Right columns from there.
type moveStep struct {
	From  Area   `json:"from"`
	Sheet string `json:"sheet"`
	Down  int    `json:"down,omitempty"`
	Right int    `json:"right,omitempty"`
}

// sortStep: the row at offset i of the area went to offset To[i]. What was
// sorted is Of, where the area is wider: the cells beside, which were empty, are
// of those rows too, and what is written there later belongs to them.
//
// Held are the cells beside them that did hold something, and stayed where they
// were: runs down a column, {column, first row, last row}. A cell in those rows that
// is in neither was empty, in a column that held something further up or down.
type sortStep struct {
	Area Area     `json:"area"`
	To   []int    `json:"to"`
	Of   *Area    `json:"of,omitempty"`
	Held [][3]int `json:"held,omitempty"`
}

// sheetStep: a sheet called Was is Now; "" for one that was not there before,
// or is not any more. One that was made is maybe a copy, of the sheet Of.
type sheetStep struct {
	Was string `json:"was,omitempty"`
	Now string `json:"now,omitempty"`
	Of  string `json:"of,omitempty"`
}

// putStep: a command brought the cells of the area, and chose where: rows added
// below a table, the result of a query. Holds stands for what they are, where the
// command may bring others another time. Into are the columns those it was given
// went to, in their order.
type putStep struct {
	Area  Area     `json:"area"`
	Of    Area     `json:"of"`
	Holds string   `json:"holds,omitempty"`
	Out   bool     `json:"out,omitempty"`  // they are taken away
	Held  [][3]int `json:"held,omitempty"` // as of a sort, where rows were added
	Into  []int    `json:"into,omitempty"`
}

// wider is an area of rows that were sorted or put, with the cells beside it that
// are of those rows: all that held nothing, out to the next cells that did. Next
// to cells at its left only the one column that borders on it, and that where it
// is not theirs as well.
func wider(a Area, g xlsx.Went) Area {
	switch {
	case g.First == 1:
		a.Col1 = 1
	case g.First > 0 && a.Col1-g.First > 1:
		a.Col1--
	}
	a.Col2 = max(a.Col2, g.Last)
	return a
}

func wayOf(went []xlsx.Went) Way {
	var w Way
	for _, g := range went {
		switch {
		case g.New != "":
			w.steps = append(w.steps, step{Sheet: &sheetStep{Now: g.New, Of: g.Sheet}})
		case g.Put:
			of := areaOf(g.Sheet, g.Src)
			put := &putStep{Area: of, Of: of, Holds: g.Holds, Into: g.Into}
			if g.Holds == "" { // rows added: what stands beside them later is theirs
				put.Area, put.Held = wider(of, g), g.Held
			}
			w.steps = append(w.steps, step{Put: put})
		case g.Gone:
			w.steps = append(w.steps, step{Sheet: &sheetStep{Was: g.Sheet}})
		case g.Rename != "" && g.Rename != g.Sheet:
			w.steps = append(w.steps, step{Sheet: &sheetStep{Was: g.Sheet, Now: g.Rename}})
		case g.Sorted:
			w.steps = append(w.steps, sorted(areaOf(g.Sheet, g.Src), g))
		case g.Move:
			if g.DR != 0 || g.DC != 0 || !strings.EqualFold(g.Sheet, g.To) {
				w.steps = append(w.steps, step{Moved: &moveStep{areaOf(g.Sheet, g.Src), g.To, g.DR, g.DC}})
			}
		case g.N != 0:
			l := lineStep{Sheet: g.Sheet, Cols: g.Cols, At: g.At, N: g.N, From: g.R1, To: g.R2}
			if !g.Cols {
				l.From, l.To = g.C1, g.C2
			}
			w.steps = append(w.steps, step{Lines: &l})
		}
	}
	return w
}

func sorted(of Area, g xlsx.Went) step {
	s := &sortStep{Area: wider(of, g), To: g.Rows, Held: g.Held}
	if s.Area != of {
		s.Of = &of
	}
	return step{Sorted: s}
}

// Moves tells whether any cell went anywhere.
func (w Way) Moves() bool {
	return slices.ContainsFunc(w.steps, func(s step) bool { return s.Put == nil })
}

// still tells whether nothing went anywhere, nor came where a command chose.
func (w Way) still() bool { return len(w.steps) == 0 }

// To is where a place of the workbook before stands in the one after; false
// when it is there no more: deleted, pasted over, or of a query's result that is
// another now. A whole row or column goes where the whole of it goes: it stays
// when only some of its cells move, as in a sort of a table.
func (w Way) To(p Place) (Place, bool) {
	for _, s := range w.steps {
		var ok bool
		if p, ok = s.to(p); !ok {
			return Place{}, false
		}
	}
	return p, true
}

// From is where a place of the workbook after stood in the one before; false
// when it was not there: a row put in, a sheet made.
func (w Way) From(p Place) (Place, bool) {
	for _, s := range slices.Backward(w.steps) {
		var ok bool
		if p, ok = s.back().to(p); !ok {
			return Place{}, false
		}
	}
	return p, true
}

// Back is the way from the workbook after to the one before.
func (w Way) Back() Way {
	out := Way{steps: make([]step, 0, len(w.steps))}
	for _, s := range slices.Backward(w.steps) {
		out.steps = append(out.steps, s.back())
	}
	return out
}

// Then is this way and then another, from where this one ends.
func (w Way) Then(next Way) Way { return Way{steps: slices.Concat(w.steps, next.steps)} }

// Along is the way on, once the same change was made at both its ends: was is
// what that moved in the workbook this way is from, now in the one it leads to.
// So a row the change put in here is the row it put in there, which no way back
// and forth would tell.
//
// A History does this for each change after one that is taken out.
func (w Way) Along(was, now Way) Way {
	here, there := was.steps, now.steps
	here, there = asWide(here, there)
	if len(here)+len(there) == 0 || w.still() && sameSteps(here, there) {
		return w
	}
	if out, ok := w.past(here, there); ok {
		return out
	}
	b := &bothStep{Way: w}
	if len(w.steps) == 1 && w.steps[0].Both != nil {
		*b = *w.steps[0].Both
	}
	b.Was, b.Now = append(slices.Clone(b.Was), here), append(slices.Clone(b.Now), there)
	return Way{steps: []step{{Both: b}}}
}

// asWide is the steps of a change made at both ends of a way, with the rows each
// sort moved as wide at one as at the other: what stands beside them is of the
// rows only where nothing kept it apart at either.
func asWide(was, now []step) ([]step, []step) {
	var sorts [2][]int
	for i, some := range [][]step{was, now} {
		for k, s := range some {
			if s.Sorted != nil {
				sorts[i] = append(sorts[i], k)
			}
		}
	}
	if len(sorts[0]) == 0 || len(sorts[0]) != len(sorts[1]) {
		return was, now
	}
	was, now = slices.Clone(was), slices.Clone(now)
	for i, k := range sorts[0] {
		a, b := *was[k].Sorted, *now[sorts[1][i]].Sorted
		x, y := a.of(), b.of()
		if left := min(x.Col1-a.Area.Col1, y.Col1-b.Area.Col1); a.Area.Col1 != 1 || b.Area.Col1 != 1 {
			a.Area.Col1, b.Area.Col1 = x.Col1-left, y.Col1-left
		}
		if right := min(a.Area.Col2-x.Col2, b.Area.Col2-y.Col2); a.Area.Col2 != MaxCols || b.Area.Col2 != MaxCols {
			a.Area.Col2, b.Area.Col2 = x.Col2+right, y.Col2+right
		}
		a.Of, b.Of = &x, &y
		if a.Area == x {
			a.Of = nil
		}
		if b.Area == y {
			b.Of = nil
		}
		was[k], now[sorts[1][i]] = step{Sorted: &a}, step{Sorted: &b}
	}
	return was, now
}

func (s *sortStep) of() Area {
	if s.Of != nil {
		return *s.Of
	}
	return s.Area
}

// A leg is a step to look for sorts and additions in: the one, or those within
// one that was made at both ends of a way, back over what came since.
type leg struct {
	step
	within []leg
}

func (w Way) legs() (out []leg) {
	for _, s := range w.steps {
		l := leg{step: s}
		if s.Both != nil {
			for _, x := range slices.Backward(slices.Concat(s.Both.Was...)) {
				l.within = append(l.within, Way{steps: []step{x.back()}}.legs()...)
			}
			l.within = append(l.within, s.Both.Way.legs()...)
		}
		out = append(out, l)
	}
	return out
}

// aside tells whether a place stands beside rows that were sorted or added, in
// the cells that went with them because they were empty: at their left (-1), their
// right (1), or not (0). in: at some step it was sorted itself, be it that it went
// with the rows before that or not.
func aside(legs []leg, p Place) (at int, in bool) {
	still := p
	side := func(area, of Area) {
		switch {
		case !area.Has(p) || p.Row < of.Row1 || p.Row > of.Row2:
		case p.Col < of.Col1:
			at = cmp.Or(at, -1)
		case p.Col > of.Col2:
			at = cmp.Or(at, 1)
		default:
			in = true
		}
		in = in || of.Has(still)
	}
	for _, l := range legs {
		switch {
		case l.Sorted != nil:
			side(l.Sorted.Area, l.Sorted.of())
		case l.Put != nil:
			side(l.Put.Area, l.Put.Of)
		case l.Both != nil:
			a, i := aside(l.within, p)
			at, in = cmp.Or(at, a), in || i
			if still != p {
				_, i = aside(l.within, still)
				in = in || i
			}
		}
		to, ok := l.to(p)
		on, here := l.through(still, asFrame)
		switch {
		case !ok && !here:
			return at, in
		case !ok:
			to = on
		case !here:
			on = to
		}
		p, still = to, on
	}
	return at, in
}

// past is the way on without looking back, where the change made at both its ends
// was about other lines or sheets than those the way moves: the way then moves
// what it did, by the numbers and names they have now. false where the two meet.
func (w Way) past(was, now []step) (Way, bool) {
	if len(was) != len(now) {
		return w, false
	}
	out := slices.Clone(w.steps)
	for k, by := range was {
		for i := range out {
			var ok bool
			if out[i], by, ok = out[i].past(by); !ok {
				return w, false
			}
		}
		if !sameSteps([]step{by}, now[k:k+1]) {
			return w, false
		}
	}
	return Way{steps: out}, true
}

// past gives a step as it is once by was made before it, and by as it is once the
// step was.
func (s step) past(by step) (step, step, bool) {
	if s.Both != nil || by.Both != nil {
		return s, by, false
	}
	if s.Put != nil || by.Put != nil || s.Sheet != nil && s.Sheet.Of != "" || by.Sheet != nil && by.Sheet.Of != "" {
		for _, a := range s.sheets() {
			for _, b := range by.sheets() {
				if strings.EqualFold(a, b) {
					return s, by, false
				}
			}
		}
	}
	if s.Sheet != nil || by.Sheet != nil {
		a, b := s.Sheet, by.Sheet
		switch {
		case a != nil && b != nil:
			for _, x := range []string{a.Was, a.Now} {
				for _, y := range []string{b.Was, b.Now} {
					if x != "" && strings.EqualFold(x, y) {
						return s, by, false
					}
				}
			}
			return s, by, true
		case a != nil:
			to, ok := by.named(a)
			return s, to, ok
		}
		to, ok := s.named(b)
		return to, by, ok
	}
	if !slices.ContainsFunc(s.sheets(), func(a string) bool {
		return slices.ContainsFunc(by.sheets(), func(b string) bool { return strings.EqualFold(a, b) })
	}) {
		return s, by, true
	}
	switch a, b := s.Lines, by.Lines; {
	case a != nil && b != nil && a.To == 0 && b.To == 0:
		if a.Cols != b.Cols {
			return s, by, true
		}
		x, y := *a, *b
		n, m := max(0, -a.N), max(0, -b.N) // lines taken out by each
		switch {
		case b.At > a.At && b.At >= a.At+n:
			y.At += a.N
		case b.At < a.At && b.At+m <= a.At:
			x.At += b.N
		default:
			return s, by, false
		}
		return step{Lines: &x}, step{Lines: &y}, true
	case b != nil && b.To == 0:
		to, ok := s.pushed(b)
		return to, by, ok
	case a != nil && a.To == 0:
		to, ok := by.pushed(a)
		return s, to, ok
	}
	return s, by, false
}

// sheets are those a step is about.
func (s step) sheets() []string {
	switch {
	case s.Lines != nil:
		return []string{s.Lines.Sheet}
	case s.Moved != nil:
		return []string{s.Moved.From.Sheet, s.Moved.Sheet}
	case s.Sorted != nil:
		return []string{s.Sorted.Area.Sheet}
	case s.Put != nil:
		return []string{s.Put.Area.Sheet}
	case s.Sheet != nil && s.Sheet.Of != "":
		return []string{s.Sheet.Of}
	}
	return nil
}

// sameSteps tells whether steps lead alike. What a sort was asked for is only said,
// and so is what stood beside.
func sameSteps(a, b []step) bool {
	return slices.EqualFunc(a, b, func(x, y step) bool {
		if x.Sorted != nil && y.Sorted != nil {
			return x.Sorted.Area == y.Sorted.Area && slices.Equal(x.Sorted.To, y.Sorted.To)
		}
		if x.Put != nil && y.Put != nil {
			a, b := x.Put, y.Put
			return a.Area == b.Area && a.Of == b.Of && a.Holds == b.Holds && a.Out == b.Out && slices.Equal(a.Into, b.Into)
		}
		return reflect.DeepEqual(x, y)
	})
}

// named is a step on a sheet that got another name; false when it was made or
// deleted.
func (s step) named(by *sheetStep) (step, bool) {
	is := func(name string) func(string) bool {
		return func(x string) bool { return name != "" && strings.EqualFold(x, name) }
	}
	on := s.sheets()
	if slices.ContainsFunc(on, is(by.Now)) {
		return s, false
	}
	if !slices.ContainsFunc(on, is(by.Was)) {
		return s, true
	}
	if by.Now == "" {
		return s, false
	}
	put := func(n *string) {
		if strings.EqualFold(*n, by.Was) {
			*n = by.Now
		}
	}
	switch {
	case s.Lines != nil:
		l := *s.Lines
		put(&l.Sheet)
		return step{Lines: &l}, true
	case s.Moved != nil:
		m := *s.Moved
		put(&m.From.Sheet)
		put(&m.Sheet)
		return step{Moved: &m}, true
	case s.Put != nil:
		p := *s.Put
		put(&p.Area.Sheet)
		put(&p.Of.Sheet)
		return step{Put: &p}, true
	case s.Sorted == nil:
		return s, false
	}
	x := *s.Sorted
	put(&x.Area.Sheet)
	if x.Of != nil {
		of := *x.Of
		put(&of.Sheet)
		x.Of = &of
	}
	return step{Sorted: &x}, true
}

// pushed is a sort or a move once whole lines were put in or taken out beside
// its cells, or columns among those sorted.
func (s step) pushed(l *lineStep) (step, bool) {
	taken := max(0, -l.N)
	beyond := func(from, to int) (int, bool) { // how far the cells from there to there are pushed
		switch {
		case l.At > to:
			return 0, true
		case l.At+taken <= from && (l.N < 0 || l.At <= from):
			return l.N, true
		}
		return 0, false
	}
	push := func(a *Area) (int, bool) {
		if l.Cols {
			n, ok := beyond(a.Col1, a.Col2)
			a.Col1, a.Col2 = a.Col1+n, a.Col2+n
			return n, ok
		}
		n, ok := beyond(a.Row1, a.Row2)
		a.Row1, a.Row2 = a.Row1+n, a.Row2+n
		return n, ok
	}
	switch {
	case s.Sorted != nil:
		x := *s.Sorted
		a := &x.Area
		if x.Of != nil {
			if as := l.areas(*x.Of); len(as) == 1 {
				x.Of = &as[0]
			}
		}
		x.Held = nil
		for _, h := range s.Sorted.Held {
			for _, b := range l.areas(Area{a.Sheet, h[1], h[0], h[2], h[0]}) {
				x.Held = append(x.Held, [3]int{b.Col1, b.Row1, b.Row2})
			}
		}
		if l.Cols && a.Col1 == 1 && a.Col2 == MaxCols {
			return step{Sorted: &x}, true // whole rows
		}
		if l.Cols && l.N > 0 {
			// A column put in goes with the one to its left, and the first with the next.
			if l.At > a.Col1 && l.At <= a.Col2+1 || l.At == 1 && a.Col1 == 1 {
				a.Col2 += l.N
				return step{Sorted: &x}, a.Col2 <= MaxCols
			}
		}
		_, ok := push(a)
		return step{Sorted: &x}, ok && a.Col2 <= MaxCols && a.Row2 <= MaxRows
	case s.Moved != nil && strings.EqualFold(s.Moved.From.Sheet, s.Moved.Sheet):
		m := *s.Moved
		to := m.to()
		n, ok := push(&m.From)
		k, ok2 := push(&to)
		if l.Cols {
			m.Right += k - n
		} else {
			m.Down += k - n
		}
		return step{Moved: &m}, ok && ok2 && m.From.Row2 <= MaxRows && to.Row2 <= MaxRows && m.From.Col2 <= MaxCols && to.Col2 <= MaxCols
	}
	return s, false
}

// Areas is where the cells of an area stand in the workbook after, as the
// fewest blocks found: none when all of them are gone, several when rows were
// put in between them or a sort spread them.
func (w Way) Areas(a Area) []Area {
	out := []Area{a}
	for _, s := range w.steps {
		var next []Area
		for _, a := range out {
			next = append(next, s.areas(a)...)
		}
		out = joined(next)
	}
	return out
}

// Formula is how a formula of the workbook before reads in the one after, as Excel
// rewrites it, "" where sheets itself went wrong: at is the cell that held it, or for
// text that is in no cell its sheet. What it reads that is gone becomes #REF!; an
// Excel table named in it (Sales[Net]) stays as it is. So what a program keeps as
// a formula or a reference (a command to run again: "=C4*D4", "Costs!B2:B9")
// goes along with the cells. As Excel has it, a sort moves rows within the places
// a formula names: it reads the same places after. But one that was sorted itself is
// shifted by the rows it went: its own row stays its own row, and the row below it
// (B3 in B2, of a column filled alike) the row below.
func (w Way) Formula(f string, at Place) (led string) {
	defer func() {
		if f := fault.Of(recover()); f != nil {
			if err := fault.Told(f); fault.Ended(err) {
				panic(f)
			}
			led = ""
		}
	}()
	body, eq := strings.CutPrefix(f, "=")
	for _, s := range w.steps {
		body = s.formula(body, at)
		if to, ok := s.to(at); ok {
			at = to
		}
	}
	body = formula.Unmarked(body)
	if eq {
		body = "=" + body
	}
	return body
}

func (s step) formula(f string, at Place) string {
	switch home := at.Sheet; {
	case s.Both != nil:
		if at.Row > 0 && at.Col > 0 && !(strings.Contains(f, ":") && formula.DepsOf(f).Multi) {
			// As a change made again has it, where that can be told.
			alone := grid.Range{R1: at.Row, C1: at.Col, R2: at.Row, C2: at.Col}
			if out, err := newFiller(Way{steps: []step{s}}).cell(f, at, alone); err == nil {
				return out
			}
		}
		return s.Both.formula(f, at)
	case s.Lines != nil:
		l, last := s.Lines, s.Lines.At-s.Lines.N-1
		switch in := l.N > 0; {
		case l.To == 0 && in:
			return formula.InsertLines(f, home, l.Sheet, l.Cols, l.At, l.N)
		case l.To == 0:
			return formula.DeleteLines(f, home, l.Sheet, l.Cols, l.At, last)
		case l.Cols && in:
			return formula.InsertCells(f, home, l.Sheet, l.From, l.To, l.At, l.N)
		case l.Cols:
			return formula.DeleteCells(f, home, l.Sheet, l.From, l.To, l.At, last)
		case in:
			return formula.InsertCellsDown(f, home, l.Sheet, l.From, l.To, l.At, l.N)
		}
		return formula.DeleteCellsUp(f, home, l.Sheet, l.From, l.To, l.At, last)
	case s.Moved != nil:
		m, now := s.Moved, home
		if m.From.Has(at) {
			now = m.Sheet
		}
		return formula.MoveRefs(f, home, now, formula.Move{From: m.From.Sheet, Src: m.From.cells(), To: m.Sheet, DR: m.Down, DC: m.Right})
	case s.Sorted != nil:
		to, _ := s.to(at)
		if at.Col > 0 && at.Row > 0 && s.Sorted.of().Has(at) {
			// It was sorted with its row, which shifts all it reads by its row, as Excel
			// has it: one of a column filled alike goes on as the column was filled.
			return formula.Shift(f, to.Row-at.Row, 0)
		}
		// References stay where they are, but those of a row that moves to the
		// row itself go with it.
		if at.Col > 0 && at.Row > 0 && to.Row != at.Row {
			f = formula.Lead(f, func(sheet string, a, b formula.Spot) (formula.Spot, formula.Spot, bool) {
				if (sheet == "" || strings.EqualFold(sheet, home)) && a.Row == at.Row && b.Row == at.Row {
					a.Row, b.Row = to.Row, to.Row
				}
				return a, b, true
			})
		}
	case s.Sheet != nil && s.Sheet.Was != "":
		if s.Sheet.Now == "" {
			return formula.DropSheet(f, s.Sheet.Was)
		}
		return formula.RenameSheet(f, s.Sheet.Was, s.Sheet.Now)
	}
	return f
}

func (s step) to(p Place) (Place, bool) {
	switch {
	case s.Both != nil:
		return s.Both.place(p, asRow)
	case s.Sheet != nil:
		switch {
		case s.Sheet.Was == "" || !strings.EqualFold(p.Sheet, s.Sheet.Was):
			// There was no sheet of the name it was given.
			return p, !strings.EqualFold(p.Sheet, s.Sheet.Now)
		case s.Sheet.Now == "":
			return p, false
		}
		p.Sheet = s.Sheet.Now
		return p, true
	case p.Row == 0 && p.Col == 0:
		return p, true
	case s.Put != nil:
		a := s.Put.Area
		if p.Row == 0 {
			return p, true
		}
		if p.Col == 0 {
			// Rows added to a table are new ones, whatever stands beside them; the
			// result of a query is put in rows that are there.
			part := s.Put.Holds != "" && (a.Col1 > 1 || a.Col2 < MaxCols)
			return p, !strings.EqualFold(p.Sheet, a.Sheet) || p.Row < a.Row1 || p.Row > a.Row2 || part
		}
		return p, !a.Has(p)
	case p.Row > 0 && p.Col > 0:
		return s.cell(p)
	}
	// A line of the sheet: gone where all its cells went to, else where it was.
	as := s.areas(p.area())
	if len(as) == 0 {
		return p, false
	}
	switch at := as[0]; {
	case len(as) > 1:
	case p.Row == 0 && at.Row1 == 1 && at.Row2 == MaxRows:
		return Place{Sheet: at.Sheet, Col: at.Col1}, true
	case p.Col == 0 && at.Col1 == 1 && at.Col2 == MaxCols:
		return Place{Sheet: at.Sheet, Row: at.Row1}, true
	}
	return p, true
}

// cell is areas for one cell, for going through all of a workbook's.
func (s step) cell(p Place) (Place, bool) {
	switch {
	case s.Lines != nil:
		l := s.Lines
		if !strings.EqualFold(p.Sheet, l.Sheet) {
			return p, true
		}
		at, other, last := &p.Row, p.Col, MaxRows
		if l.Cols {
			at, other, last = &p.Col, p.Row, MaxCols
		}
		if l.To > 0 && (other < l.From || other > l.To) || *at < l.At {
			return p, true
		}
		if l.N < 0 && *at < l.At-l.N {
			return p, false
		}
		*at += l.N
		return p, *at <= last
	case s.Moved != nil:
		if s.Moved.From.Has(p) {
			return Place{s.Moved.Sheet, p.Row + s.Moved.Down, p.Col + s.Moved.Right}, true
		}
		return p, !s.Moved.to().Has(p)
	case s.Sorted != nil:
		if i := p.Row - s.Sorted.Area.Row1; s.Sorted.Area.Has(p) && i < len(s.Sorted.To) {
			p.Row = s.Sorted.Area.Row1 + s.Sorted.To[i]
		}
	}
	return p, true
}

func (s step) back() step {
	switch {
	case s.Both != nil:
		return step{Both: &bothStep{s.Both.Way.Back(), s.Both.Now, s.Both.Was}}
	case s.Lines != nil:
		l := *s.Lines
		l.N = -l.N
		return step{Lines: &l}
	case s.Put != nil:
		p := *s.Put
		p.Out = !p.Out
		return step{Put: &p}
	case s.Moved != nil:
		m := *s.Moved
		return step{Moved: &moveStep{m.to(), m.From.Sheet, -m.Down, -m.Right}}
	case s.Sorted != nil:
		to := make([]int, len(s.Sorted.To))
		for i, n := range s.Sorted.To {
			to[n] = i
		}
		return step{Sorted: &sortStep{s.Sorted.Area, to, s.Sorted.Of, s.Sorted.Held}}
	case s.Sheet != nil:
		return step{Sheet: &sheetStep{Was: s.Sheet.Now, Now: s.Sheet.Was}}
	}
	return s
}

// brings tells whether a place of the workbook after was brought by the way: a
// line put in, a sheet made.
func (w Way) brings(p Place) bool {
	for _, s := range slices.Backward(w.steps) {
		switch {
		case s.Both != nil:
			for _, some := range slices.Backward(s.Both.Now) {
				for _, x := range slices.Backward(some) {
					var ok bool
					if p, ok = x.back().to(p); !ok {
						return false // a change made at both ends did
					}
				}
			}
			if s.Both.Way.brings(p) {
				return true
			}
			var ok bool
			if p, ok = s.Both.Way.From(p); !ok {
				return false
			}
			for _, some := range s.Both.Was {
				if p, ok = (Way{steps: some}).To(p); !ok {
					return false
				}
			}
			continue
		case s.Put != nil && s.Put.Out:
			continue
		}
		q, ok := s.back().to(p)
		if !ok {
			return s.Moved == nil // a place cut empty is the one it was
		}
		p = q
	}
	return false
}

func (m *moveStep) to() Area {
	a := m.From
	return Area{m.Sheet, a.Row1 + m.Down, a.Col1 + m.Right, a.Row2 + m.Down, a.Col2 + m.Right}
}

// areas is where the step puts the cells of an area.
func (s step) areas(a Area) []Area {
	switch {
	case s.Both != nil:
		return s.Both.areas(a)
	case s.Sheet != nil:
		p, ok := s.to(Place{Sheet: a.Sheet})
		if !ok {
			return nil
		}
		a.Sheet = p.Sheet
		return []Area{a}
	case s.Lines != nil:
		return s.Lines.areas(a)
	case s.Put != nil:
		if over, ok := shared(a, s.Put.Area); ok && (a.Row1 > 1 || a.Row2 < MaxRows) {
			return without(a, over)
		}
		return []Area{a}
	case s.Moved != nil:
		m, dst := s.Moved, s.Moved.to()
		var out []Area
		stays := []Area{a}
		if in, ok := shared(a, m.From); ok {
			stays = without(a, in)
			out = append(out, (&moveStep{in, m.Sheet, m.Down, m.Right}).to())
		}
		for _, a := range stays {
			if over, ok := shared(a, dst); ok {
				out = append(out, without(a, over)...)
			} else {
				out = append(out, a)
			}
		}
		return out
	case s.Sorted != nil:
		in, ok := shared(a, s.Sorted.Area)
		if !ok {
			return []Area{a}
		}
		out := without(a, in)
		top := s.Sorted.Area.Row1
		rows := make([]int, 0, in.Row2-in.Row1+1)
		for r := in.Row1; r <= in.Row2; r++ {
			to := r
			if i := r - top; i < len(s.Sorted.To) {
				to = top + s.Sorted.To[i]
			}
			rows = append(rows, to)
		}
		slices.Sort(rows)
		for i := 0; i < len(rows); {
			j := i + 1
			for j < len(rows) && rows[j] == rows[j-1]+1 {
				j++
			}
			out = append(out, Area{in.Sheet, rows[i], in.Col1, rows[j-1], in.Col2})
			i = j
		}
		return out
	}
	return []Area{a}
}

func (l *lineStep) areas(a Area) []Area {
	if !strings.EqualFold(a.Sheet, l.Sheet) {
		return []Area{a}
	}
	whole := a.Row1 <= 1 && a.Row2 >= MaxRows
	last := MaxRows
	if l.Cols {
		whole, last = a.Col1 <= 1 && a.Col2 >= MaxCols, MaxCols
	}
	if whole && l.To == 0 {
		return []Area{a} // all the lines there are
	}
	band := a
	if l.To > 0 {
		b := Area{a.Sheet, 1, l.From, MaxRows, l.To}
		if l.Cols {
			b = Area{a.Sheet, l.From, 1, l.To, MaxCols}
		}
		var ok bool
		if band, ok = shared(a, b); !ok {
			return []Area{a}
		}
	}
	out := without(a, band)
	put := func(from, to int) {
		b := band
		if from, to = max(from, 1), min(to, last); from > to {
			return
		}
		if l.Cols {
			b.Col1, b.Col2 = from, to
		} else {
			b.Row1, b.Row2 = from, to
		}
		out = append(out, b)
	}
	from, to := band.Row1, band.Row2
	if l.Cols {
		from, to = band.Col1, band.Col2
	}
	next := l.At // the first line that moves
	if l.N < 0 {
		next -= l.N
	}
	put(from, min(to, l.At-1))
	put(max(from, next)+l.N, to+l.N)
	return out
}

func shared(a, b Area) (Area, bool) {
	if !strings.EqualFold(a.Sheet, b.Sheet) {
		return Area{}, false
	}
	out := Area{a.Sheet, max(a.Row1, b.Row1), max(a.Col1, b.Col1), min(a.Row2, b.Row2), min(a.Col2, b.Col2)}
	return out, out.Row1 <= out.Row2 && out.Col1 <= out.Col2
}

// without is a less b, which lies in it.
func without(a, b Area) []Area {
	var out []Area
	for _, x := range [4]Area{
		{a.Sheet, a.Row1, a.Col1, b.Row1 - 1, a.Col2},
		{a.Sheet, b.Row1, a.Col1, b.Row2, b.Col1 - 1},
		{a.Sheet, b.Row1, b.Col2 + 1, b.Row2, a.Col2},
		{a.Sheet, b.Row2 + 1, a.Col1, a.Row2, a.Col2},
	} {
		if x.Row1 <= x.Row2 && x.Col1 <= x.Col2 {
			out = append(out, x)
		}
	}
	return out
}

// joined puts areas that touch along a whole side together.
func joined(as []Area) []Area {
	if len(as) < 2 {
		return as
	}
	down := func(a, b Area) int {
		return cmpAll(strings.Compare(a.Sheet, b.Sheet), a.Col1-b.Col1, a.Col2-b.Col2, a.Row1-b.Row1)
	}
	across := func(a, b Area) int {
		return cmpAll(strings.Compare(a.Sheet, b.Sheet), a.Row1-b.Row1, a.Row2-b.Row2, a.Col1-b.Col1)
	}
	for _, pass := range []func(a, b Area) int{across, down, across} {
		slices.SortFunc(as, pass)
		out := as[:1]
		for _, a := range as[1:] {
			l := &out[len(out)-1]
			switch {
			case a.Sheet == l.Sheet && l.cells().Union(a.cells()) == l.cells(): // in it already
			case a.Sheet == l.Sheet && a.Col1 == l.Col1 && a.Col2 == l.Col2 && a.Row1 == l.Row2+1:
				l.Row2 = a.Row2
			case a.Sheet == l.Sheet && a.Row1 == l.Row1 && a.Row2 == l.Row2 && a.Col1 == l.Col2+1:
				l.Col2 = a.Col2
			default:
				out = append(out, a)
			}
		}
		as = out
	}
	slices.SortFunc(as, func(a, b Area) int {
		return cmpAll(strings.Compare(a.Sheet, b.Sheet), a.Row1-b.Row1, a.Col1-b.Col1)
	})
	return as
}

func cmpAll(ns ...int) int {
	for _, n := range ns {
		if n != 0 {
			return n
		}
	}
	return 0
}

// MarshalJSON writes the way down.
func (w Way) MarshalJSON() ([]byte, error) {
	if w.steps == nil {
		return []byte("[]"), nil
	}
	return json.Marshal(w.steps)
}

// UnmarshalJSON reads one MarshalJSON wrote.
func (w *Way) UnmarshalJSON(b []byte) error {
	var steps []step
	if err := json.Unmarshal(b, &steps); err != nil {
		return err
	}
	if err := known(steps); err != nil {
		return err
	}
	w.steps = steps
	return nil
}

// known tells what is wrong with steps that were read.
func known(steps []step) error {
	for i, s := range steps {
		n := 0
		for _, is := range []bool{s.Lines != nil, s.Moved != nil, s.Sorted != nil, s.Sheet != nil, s.Both != nil, s.Put != nil} {
			if is {
				n++
			}
		}
		if n != 1 {
			return fmt.Errorf("step %d of the way is of a kind not known here", i+1)
		}
		if s.Both != nil {
			if len(s.Both.Was) != len(s.Both.Now) {
				return fmt.Errorf("step %d of the way has not all of its changes at both ends", i+1)
			}
			for _, some := range slices.Concat(s.Both.Was, s.Both.Now) {
				if err := known(some); err != nil {
					return err
				}
			}
		}
		if s.Sorted != nil {
			seen := make([]bool, len(s.Sorted.To))
			for _, to := range s.Sorted.To {
				if to < 0 || to >= len(seen) || seen[to] {
					return fmt.Errorf("step %d of the way does not say where each row went", i+1)
				}
				seen[to] = true
			}
		}
		if !slices.IsSortedFunc(s.held(), func(a, b [3]int) int { return slices.Compare(a[:], b[:]) }) {
			return fmt.Errorf("step %d of the way does not say in order what stood beside", i+1)
		}
	}
	return nil
}

// Steps says what moved, a line for each step in the order made: "2 rows in
// before Costs!5:5", "Costs!A2:F9 sorted".
func (w Way) Steps() []string {
	var out []string
	for _, s := range w.steps {
		if s.Both != nil {
			out = append(out, s.Both.Way.Steps()...)
			continue
		}
		out = append(out, s.String())
	}
	return out
}

func (s step) String() string {
	switch {
	case s.Lines != nil:
		l := s.Lines
		n, word := max(l.N, -l.N), "row"
		a := Area{l.Sheet, l.At, 1, l.At, MaxCols}
		if l.Cols {
			word, a = "column", Area{l.Sheet, 1, l.At, MaxRows, l.At}
		}
		if l.N < 0 {
			if a.Row2 += n - 1; l.Cols {
				a.Row2, a.Col2 = MaxRows, l.At+n-1
			}
		}
		if l.To > 0 {
			if l.Cols {
				a.Row1, a.Row2 = l.From, l.To
			} else {
				a.Col1, a.Col2 = l.From, l.To
			}
		}
		if n != 1 {
			word += "s"
		}
		if l.N < 0 {
			return fmt.Sprintf("%d %s out: %s", n, word, a)
		}
		return fmt.Sprintf("%d %s in before %s", n, word, a)
	case s.Moved != nil:
		return fmt.Sprintf("%s moved to %s", s.Moved.From, s.Moved.to())
	case s.Sorted != nil && s.Sorted.Of != nil:
		return fmt.Sprintf("%s sorted", *s.Sorted.Of)
	case s.Sorted != nil:
		return fmt.Sprintf("%s sorted", s.Sorted.Area)
	case s.Put != nil:
		if s.Put.Out {
			return fmt.Sprintf("%s taken away", s.Put.Of)
		}
		return fmt.Sprintf("%s added", s.Put.Of)
	case s.Sheet != nil && s.Sheet.Was == "":
		return "sheet " + s.Sheet.Now + " made"
	case s.Sheet != nil && s.Sheet.Now == "":
		return "sheet " + s.Sheet.Was + " deleted"
	case s.Sheet != nil:
		return "sheet " + s.Sheet.Was + " renamed " + s.Sheet.Now
	}
	return ""
}
