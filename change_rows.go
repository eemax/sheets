package sheets

import (
	"runtime"
	"slices"
	"strings"
	"sync/atomic"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// What a change did is told row by row, in parts side by side: most rows of a large
// sheet are as they were, or went as a whole.

// inParts has fn go through 0 to n in pieces, side by side, each called for a run of
// them; k is which.
func inParts(n, piece int, fn func(k, from, to int)) {
	parts := (n + piece - 1) / piece
	workers := min(runtime.GOMAXPROCS(0), parts)
	if workers < 2 {
		for k := range parts {
			fn(k, k*piece, min(n, (k+1)*piece))
		}
		return
	}
	var next atomic.Int64
	var g fault.Group
	for range workers {
		g.Go("what a change did", func() {
			for k := int(next.Add(1)) - 1; k < parts; k = int(next.Add(1)) - 1 {
				fn(k, k*piece, min(n, (k+1)*piece))
			}
		})
	}
	g.Wait()
}

// inLots gathers what fn adds for each of n, in their order.
func inLots[T any](n int, fn func(out []T, i int) []T) []T {
	const piece = 2048
	parts := make([][]T, (n+piece-1)/piece)
	inParts(n, piece, func(k, from, to int) {
		var out []T
		for i := from; i < to; i++ {
			out = fn(out, i)
		}
		parts[k] = out
	})
	return slices.Concat(parts...)
}

// trail leads the cells of whole rows along a way.
type trail struct {
	way        Way
	rows, cols *Way // where it only puts whole lines in and out: each kind alone
}

func newTrail(w Way) *trail {
	t := &trail{way: w}
	var rows, cols Way
	for _, s := range w.steps {
		switch {
		case s.Sheet != nil:
			rows.steps, cols.steps = append(rows.steps, s), append(cols.steps, s)
		case s.Lines != nil && s.Lines.To == 0 && s.Lines.Cols:
			cols.steps = append(cols.steps, s)
		case s.Lines != nil && s.Lines.To == 0:
			rows.steps = append(rows.steps, s)
		default:
			return t
		}
	}
	t.rows, t.cols = &rows, &cols
	return t
}

// ledRow is where the cells of a row are led: to is by column, from 1, the zero Place for
// one that is there no more.
type ledRow struct {
	to []Place
	// one tells that all that are there are of one row, that of at, and cols is which
	// columns they have there, the same number for the same ones.
	one  bool
	at   Place
	cols int
}

// leader is a trail in use by one worker, on one sheet.
type leader struct {
	*trail
	sheet string
	n     int // columns
	out   ledRow
	last  []int32 // the columns of the row before
	now   []int32
	whole []Place
	seen  map[string]int
	key   []byte
}

func (t *trail) on(sheet string, n int) *leader {
	l := &leader{trail: t, sheet: sheet, n: n, seen: map[string]int{}, now: make([]int32, n), last: make([]int32, n)}
	l.out.to = make([]Place, n)
	if t.cols != nil {
		l.whole = make([]Place, n)
		for i := range l.whole {
			l.whole[i], _ = t.cols.To(Place{sheet, 1, i + 1})
		}
		l.out.cols = 1
	}
	return l
}

// row gives where the cells of a row are led; it is good until the next.
func (l *leader) row(row int) *ledRow {
	o := &l.out
	if l.cols != nil {
		at, ok := l.rows.To(Place{l.sheet, row, 1})
		if o.one, o.at = true, at; !ok {
			o.at = Place{}
			clear(o.to)
			return o
		}
		for i, p := range l.whole {
			if p != (Place{}) {
				p.Row = at.Row
			}
			o.to[i] = p
		}
		return o
	}
	o.one, o.at = true, Place{}
	for i := range o.to {
		p, ok := l.way.To(Place{l.sheet, row, i + 1})
		if !ok {
			p = Place{}
		}
		o.to[i], l.now[i] = p, int32(p.Col)
		if !ok {
			continue
		}
		if o.at.Row == 0 {
			o.at = Place{p.Sheet, p.Row, 1}
		} else if o.at.Row != p.Row || o.at.Sheet != p.Sheet {
			o.one = false
		}
	}
	if o.one && (o.cols == 0 || !slices.Equal(l.now, l.last)) {
		copy(l.last, l.now)
		l.key = l.key[:0]
		for _, c := range l.now {
			l.key = append(l.key, byte(c), byte(c>>8), byte(c>>16))
		}
		n, ok := l.seen[string(l.key)]
		if !ok {
			n = len(l.seen) + 1
			l.seen[string(l.key)] = n
		}
		o.cols = n
	}
	return o
}

// restyled are the cells of a sheet within used that look otherwise than where they
// came from.
func restyled(before, after *xlsx.Sight, back Way, name string, used grid.Range) []Area {
	type pair struct {
		now, was xlsx.RowLooks
		cols     int
		from     string
	}
	n := used.R2 - used.R1 + 1
	if used.Empty() || n < 1 {
		return nil
	}
	const piece = 2048
	parts := make([][]Area, (n+piece-1)/piece)
	way := newTrail(back)
	inParts(n, piece, func(k, from, to int) {
		l := way.on(name, used.C2)
		met := map[pair][][2]int{}
		var out []Area
		var last [][2]int
		for i := from; i < to; i++ {
			row := used.R1 + i
			at := l.row(row)
			if at.one && at.at.Row == 0 {
				last = nil
				continue // all of it is new
			}
			var key pair
			var ok1, ok2 bool
			if at.one {
				key.cols, key.from = at.cols, at.at.Sheet
				key.now, ok1 = after.RowLooks(name, row)
				key.was, ok2 = before.RowLooks(at.at.Sheet, at.at.Row)
			}
			runs, known := met[key]
			if !ok1 || !ok2 || !known {
				runs = nil
				start := 0
				for col := used.C1; col <= used.C2+1; col++ {
					other := false
					if col <= used.C2 {
						if p := at.to[col-1]; p != (Place{}) {
							other = after.LookAt(name, row, col) != before.LookAt(p.Sheet, p.Row, p.Col)
						}
					}
					switch {
					case other && start == 0:
						start = col
					case !other && start > 0:
						runs = append(runs, [2]int{start, col - 1})
						start = 0
					}
				}
				if ok1 && ok2 {
					met[key] = runs
				}
			}
			if len(runs) > 0 && len(runs) == len(last) && slices.Equal(runs, last) { // as the row above
				for j := range runs {
					out[len(out)-1-j].Row2 = row
				}
				continue
			}
			for _, r := range runs {
				out = append(out, Area{name, row, r[0], row, r[1]})
			}
			last = runs
		}
		parts[k] = out
	})
	return slices.Concat(parts...)
}

// cellPair is a cell now, and where it came from: the zero Place for one that is new.
type cellPair struct{ now, was Place }

// unlike are the cells of a sheet that hold something else than where they came from,
// were written, or may show something else.
func (c *Change) unlike(before *grid.Workbook, sh *grid.Sheet, back Way) []cellPair {
	const piece = 2048
	n, wide := sh.Rows(), 0
	for row := 1; row <= n; row++ {
		wide = max(wide, sh.RowLen(row))
	}
	if n == 0 {
		return nil
	}
	wrote, low := c.run.Wrote(), strings.ToLower(sh.Name) // known before it is asked side by side
	parts := make([][]cellPair, (n+piece-1)/piece)
	way := newTrail(back)
	inParts(n, piece, func(k, from, to int) {
		l := way.on(sh.Name, wide)
		var out []cellPair
		name, old := "", (*grid.Sheet)(nil)
		for row := from + 1; row <= to; row++ {
			cells := sh.Row(row)
			if len(cells) == 0 {
				continue
			}
			any := wrote.HasRow(low, row)
			at := l.row(row)
			for i := range cells {
				a, was := &cells[i], at.to[i]
				if was == (Place{}) {
					if !a.IsEmpty() || any && wrote.Has(low, row, i+1) {
						out = append(out, cellPair{Place{sh.Name, row, i + 1}, was})
					}
					continue
				}
				if was.Sheet != name {
					name, old = was.Sheet, before.Sheet(was.Sheet)
				}
				var b *grid.Cell
				if old != nil {
					b = old.At(was.Row, was.Col)
				}
				if !(any && wrote.Has(low, row, i+1)) && (b == nil && a.IsEmpty() || b != nil && !a.Pending && same(a, b)) {
					continue
				}
				out = append(out, cellPair{Place{sh.Name, row, i + 1}, was})
			}
		}
		parts[k] = out
	})
	return slices.Concat(parts...)
}

// leftBehind are the cells there were whose place now is past the end of its row.
func (c *Change) leftBehind(before, after *grid.Workbook, w Way) []cellPair {
	var out []cellPair
	way := newTrail(w)
	wrote := c.run.Wrote() // known before it is asked side by side
	ends := map[string]*grid.Sheet{}
	for _, sh := range after.Sheets {
		ends[sh.Name] = sh
	}
	for _, old := range before.Sheets {
		const piece = 2048
		n, wide := old.Rows(), 0
		for row := 1; row <= n; row++ {
			wide = max(wide, old.RowLen(row))
		}
		if n == 0 {
			continue
		}
		parts := make([][]cellPair, (n+piece-1)/piece)
		inParts(n, piece, func(k, from, to int) {
			l := way.on(old.Name, wide)
			name, sh := "", (*grid.Sheet)(nil)
			for row := from + 1; row <= to; row++ {
				cells := old.Row(row)
				if len(cells) == 0 {
					continue
				}
				at := l.row(row)
				for i := range cells {
					p := at.to[i]
					if p == (Place{}) || cells[i].IsEmpty() && !wrote.Has(strings.ToLower(p.Sheet), p.Row, p.Col) {
						continue
					}
					if p.Sheet != name {
						name, sh = p.Sheet, ends[p.Sheet]
						if sh == nil {
							for n, s := range ends {
								if strings.EqualFold(n, name) {
									sh = s
								}
							}
						}
					}
					if sh != nil && p.Col > sh.RowLen(p.Row) {
						parts[k] = append(parts[k], cellPair{Place{sh.Name, p.Row, p.Col}, Place{old.Name, row, i + 1}})
					}
				}
			}
		})
		out = slices.Concat(out, slices.Concat(parts...))
	}
	return out
}
