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
	if s.uncounted || s.before == nil || !isXLSX(s.before) {
		return ""
	}
	wasProtected := old.Protection()
	locks := wasProtected.Sheets
	if !wasProtected.Structure && len(locks) == 0 {
		return ""
	}
	nowProtected := saved.Protection()
	still := nowProtected.Sheets
	var said []string
	if wasProtected.TabsChanged(nowProtected) {
		said = append(said, "workbook structure is protected, and Excel would refuse this edit to the sheet tabs")
	}
	if len(locks) == 0 {
		return strings.Join(said, ". ")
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
	for sheet, set := range s.written.Sheets() {
		for row, col := range set.All() {
			was, ok := before(cellPos{sheet, row, col}, len(s.ops))
			if l := locks[was.sheet]; ok && l != nil && l.Locked(was.row, was.col) {
				f := on(was.sheet)
				if f.cells++; len(f.first) < changeListed {
					f.first = append(f.first, grid.CellName(row, col))
				}
			}
		}
	}
	given, styled := map[string]bool{}, map[string]bool{}
	// The lock on a cell governs its value. Formatting it needs its own
	// permission even when the value is open to everyone. A note or a
	// hyperlink is also in given, but neither is a request to format.
	if len(s.given) != 0 {
		for _, st := range xlsx.StyledSince(s.before, s.after) {
			styled[strings.ToLower(st.Sheet)] = true
		}
	}
	for _, g := range s.given {
		if g.Copied {
			continue
		}
		// A cell on a newly inserted line has no earlier address, but
		// the sheet's permissions still apply there.
		given[strings.ToLower(g.Sheet)] = true
		r := g.Range
		was, ok := before(cellPos{strings.ToLower(g.Sheet), r.R1, r.C1}, len(s.ops))
		l := locks[was.sheet]
		if !ok || l == nil {
			continue
		}
		at := grid.Range{R1: was.row, C1: was.col, R2: was.row + r.Rows() - 1, C2: was.col + r.Cols() - 1}
		if !l.May("formatCells") && l.AnyLocked(at) {
			f := on(was.sheet)
			if name := r.String(); !slices.Contains(f.given, name) {
				f.given = append(f.given, name)
			}
		}
	}
	// A sort needs permission even when every cell is unlocked. When it
	// has permission, blank cells that were not written count too.
	steps := map[string][]xlsx.LockStep{}
	bulk := deleted
	if len(s.went) != len(s.ops) { // a sort may separate runs of deletions
		bulk = nil
	}
	step := 0
	for i := range s.went {
		w := &s.went[i]
		was, ok := before(cellPos{sheet: strings.ToLower(w.Sheet)}, step)
		if ok && locks[was.sheet] != nil && (w.Sorted || w.N != 0) && (bulk == nil || i == 0) {
			steps[was.sheet] = append(steps[was.sheet], xlsx.LockStep{Went: w, Deleted: bulk})
		}
		if !w.Sorted {
			if step < len(s.ops) && w.LineOp == s.ops[step] {
				step++
			}
			continue
		}
		if l := locks[was.sheet]; ok && l != nil {
			if !l.May("sort") {
				on(was.sheet).add("sorting is not allowed")
			} else if on(was.sheet).cells == 0 {
				top, ok := before(cellPos{strings.ToLower(w.Sheet), w.Src.R1, w.Src.C1}, step)
				if ok && l.AnyLocked(grid.Range{R1: top.row, C1: top.col, R2: top.row + w.Src.Rows() - 1, C2: top.col + w.Src.Cols() - 1}) {
					on(was.sheet).add("ranges with locked cells may not be sorted")
				}
			}
		}
	}
	for i, op := range s.ops {
		if op.N == 0 {
			continue
		}
		p := cellPos{sheet: strings.ToLower(op.Sheet)}
		was, ok := before(p, i)
		l := locks[was.sheet]
		if !ok || l == nil {
			continue
		}
		if op.R2 > 0 || op.C2 > 0 {
			on(was.sheet).add("tables may not be changed")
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
		if !may {
			on(was.sheet).add(said)
		}
	}
	for sheet, l := range locks {
		f := on(sheet)
		name := named(sheet)
		edit := xlsx.LockEdit{Steps: steps[sheet], Given: given[name] && len(f.given) == 0, Styled: styled[name],
			Following: len(s.ops)+len(s.names) > 0}
		for _, why := range l.Refused(still[name], edit) {
			f.add(why)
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
	for _, l := range out {
		said = append(said, l.String())
	}
	return strings.Join(said, ". ")
}

func (l *lockedOn) add(reason string) {
	if !slices.Contains(l.lines, reason) {
		l.lines = append(l.lines, reason)
	}
}
