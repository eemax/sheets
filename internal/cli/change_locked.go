package cli

import (
	"cmp"
	"fmt"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/xlsx"
)

// A sheet's protection is Excel's to keep: sheets edits what it is told to. That Excel
// would have refused is said, once for a command, since whoever protected the sheet meant
// something by it.

const lockedLooked = 10_000 // of the cells given a look, those looked at one by one

// lockedOn is what a command did to a sheet that its protection does not allow.
type lockedOn struct {
	sheet string // as it is named now
	cells int
	first []string
	given []string // ranges given a look, a rule or a note
	lines []string
}

func (l *lockedOn) String() string {
	var parts []string
	if l.cells == 1 {
		parts = append(parts, l.first[0]+" is locked")
	} else if l.cells > 1 {
		parts = append(parts, fmt.Sprintf("%d cells are locked (%s%s)", l.cells, strings.Join(l.first, ", "), more(l.cells, len(l.first))))
	} else if len(l.given) > 0 {
		some := l.given[:min(len(l.given), changeListed)]
		parts = append(parts, fmt.Sprintf("locked cells are given a look, a rule or a note (%s%s)", strings.Join(some, ", "), more(len(l.given), len(some))))
	}
	return fmt.Sprintf("%s is protected, and Excel would refuse this edit: %s", l.sheet, strings.Join(append(parts, l.lines...), "; "))
}

// opBack is where a cell was before a change of lines; false where it was not.
func opBack(op xlsx.LineOp, p cellPos) (cellPos, bool) {
	switch {
	case op.Move:
		return p, true // what was written where it stands
	case op.Rename != "":
		if p.sheet == strings.ToLower(op.Rename) {
			p.sheet = strings.ToLower(op.Sheet)
		}
		return p, true
	case p.sheet != strings.ToLower(op.Sheet):
		return p, true
	case op.Gone:
		return p, false // another sheet of the name
	case op.R2 > 0 && (p.row < op.R1 || p.row > op.R2) || op.C2 > 0 && (p.col < op.C1 || p.col > op.C2):
		return p, true
	}
	at := &p.row
	if op.Cols {
		at = &p.col
	}
	switch {
	case op.N > 0 && *at >= op.At+op.N, op.N < 0 && *at >= op.At:
		*at -= op.N
	case op.N > 0 && *at >= op.At:
		return p, false
	}
	return p, true
}

// before is where a cell of the file now was when the first upTo changes of lines had not
// been made.
func (s *session) placeBefore(p cellPos, upTo int) (cellPos, bool) {
	for i := upTo - 1; i >= 0; i-- {
		var ok bool
		if p, ok = opBack(s.ops[i], p); !ok {
			return p, false
		}
	}
	return p, true
}

// lockedEdits is what the command changed of protected sheets that Excel would not let
// anybody change, in one line; "" for nothing.
func (s *session) lockedEdits(old, saved *xlsx.Unpacked) string {
	if s.uncounted || s.before == nil || !isXLSX(s.before) || s.written.Len()+len(s.given)+len(s.ops) == 0 {
		return ""
	}
	renamed := s.renamed()
	named := func(sheet string) string { // as the sheet of that name before is now
		if now, ok := renamed[sheet]; ok {
			return strings.ToLower(now)
		}
		return sheet
	}
	// A row taken out from the bottom up has not moved at the time
	// it goes. A remaining row can be led back in one lookup.
	target, deleted := s.deletedRows()
	before := func(p cellPos, upTo int) (cellPos, bool) {
		if deleted == nil {
			return s.placeBefore(p, upTo)
		}
		if p.sheet == target && upTo == len(s.ops) {
			p.row = deleted.Then(p.row)
		}
		return p, true
	}
	type cell struct {
		now cellPos
		was cellPos
	}
	var cells []cell
	touched := map[string]bool{}
	for sheet, set := range s.written.Sheets() {
		for row, col := range set.All() {
			p := cellPos{sheet, row, col}
			if was, ok := before(p, len(s.ops)); ok {
				cells = append(cells, cell{p, was})
				touched[was.sheet] = true
			}
		}
	}
	type block struct {
		sheet string
		r     grid.Range
		was   cellPos
	}
	var given []block
	give := func(sheet string, r grid.Range, upTo int) {
		if was, ok := before(cellPos{strings.ToLower(sheet), r.R1, r.C1}, upTo); ok {
			given = append(given, block{strings.ToLower(sheet), r, was})
			touched[was.sheet] = true
		}
	}
	for _, g := range s.given {
		if !g.Copied {
			give(g.Sheet, g.Range, len(s.ops))
		}
	}
	for i, op := range s.ops {
		if was, ok := before(cellPos{strings.ToLower(op.Sheet), max(op.R1, 1), max(op.C1, 1)}, i); ok && op.N != 0 {
			touched[was.sheet] = true
		}
	}
	locks := old.Locks(func(sheet string) bool { return touched[strings.ToLower(sheet)] })
	if len(locks) == 0 {
		return ""
	}
	still := saved.Locks(func(string) bool { return true })
	for sheet := range locks {
		if still[named(sheet)] == nil { // its protection is off, or it is gone
			delete(locks, sheet)
		}
	}
	found := map[string]*lockedOn{}
	on := func(sheet string) *lockedOn {
		l := found[sheet]
		if l == nil {
			l = &lockedOn{sheet: still[named(sheet)].Sheet}
			found[sheet] = l
		}
		return l
	}
	for sheet, l := range locks {
		rows := map[int]bool{}
		for _, c := range cells {
			if c.was.sheet == sheet {
				rows[c.was.row] = true
			}
		}
		l.Look(rows)
	}
	slices.SortFunc(cells, func(a, b cell) int {
		return cmp.Or(cmp.Compare(a.now.row, b.now.row), cmp.Compare(a.now.col, b.now.col))
	})
	for _, c := range cells {
		if l := locks[c.was.sheet]; l != nil && l.Locked(c.was.row, c.was.col) {
			f := on(c.was.sheet)
			if f.cells++; len(f.first) < changeListed {
				f.first = append(f.first, grid.CellName(c.now.row, c.now.col))
			}
		}
	}
	for _, g := range given {
		l := locks[g.was.sheet]
		if l == nil || l.May("formatCells") {
			continue
		}
		high, wide := g.r.R2-g.r.R1+1, g.r.C2-g.r.C1+1
		rows := map[int]bool{}
		for i := range min(high, max(lockedLooked/wide, 1)) {
			rows[g.was.row+i] = true
		}
		l.Look(rows)
		if at := g.r.String(); blockLocked(l, g.was, rows, wide) && !slices.Contains(on(g.was.sheet).given, at) {
			on(g.was.sheet).given = append(on(g.was.sheet).given, at)
		}
	}
	for i, op := range s.ops {
		if op.N == 0 || op.R2 > 0 || op.C2 > 0 {
			continue
		}
		p := cellPos{strings.ToLower(op.Sheet), 1, 1}
		was, ok := before(p, i)
		l := locks[was.sheet]
		if !ok || l == nil {
			continue
		}
		lines, may := map[bool]string{true: "columns", false: "rows"}[op.Cols], true
		said := lines + " may not be inserted"
		if op.N > 0 {
			may = l.May(map[bool]string{true: "insertColumns", false: "insertRows"}[op.Cols])
		} else {
			said = lines + " may not be deleted"
			if l.May(map[bool]string{true: "deleteColumns", false: "deleteRows"}[op.Cols]) {
				said = lines + " with locked cells may not be deleted"
			}
			for n := op.At; n < op.At-op.N && may; n++ {
				p.row, p.col = n, 1
				if op.Cols {
					p.row, p.col = 1, n
				}
				if q, ok := before(p, i); ok {
					may = l.MayGo(op.Cols, map[bool]int{true: q.col, false: q.row}[op.Cols])
				}
			}
		}
		if !may && !slices.Contains(on(was.sheet).lines, said) {
			on(was.sheet).lines = append(on(was.sheet).lines, said)
		}
	}
	var out []*lockedOn
	for _, l := range found {
		if l.cells+len(l.given)+len(l.lines) > 0 {
			out = append(out, l)
		}
	}
	slices.SortFunc(out, func(a, b *lockedOn) int {
		return cmp.Or(cmp.Compare(slices.Index(s.order, a.sheet), slices.Index(s.order, b.sheet)), strings.Compare(a.sheet, b.sheet))
	})
	var said []string
	for _, l := range out {
		said = append(said, l.String())
	}
	return strings.Join(said, ". ")
}

func blockLocked(l *xlsx.Locks, from cellPos, rows map[int]bool, wide int) bool {
	for row := range rows {
		for col := from.col; col < from.col+min(wide, lockedLooked); col++ {
			if l.Locked(row, col) {
				return true
			}
		}
	}
	return false
}
