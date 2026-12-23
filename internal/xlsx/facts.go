package xlsx

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"maps"
	"path"
	"slices"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
)

// What an edit of a held workbook has to know of it, kept with its State so
// that the next edit need not work it out again: the parts of the package an
// edit looks at, the style of every cell, and which formula reads which cells.
// For a workbook of 44,000 formulas that is a third of a second, and typing
// into a cell a few milliseconds once it is known.
//
// Everything here is shared by the states it holds for and never changed: a
// state after a typed cell has the facts of the one before, with what the edit
// changed laid over them (see quick.go).

type facts struct {
	zr       *zip.Reader // of the last state written: a typed cell changes sheets and styles alone
	data     []byte
	p        *pkg
	wbPath   string
	parts    map[string]string
	tables   []tableSource
	prefixed bool

	recs                  []Record // recorded styling
	stylesPart, themePart string
	xfFmt                 []uint16               // cell style → number format, as the cells have it
	looks                 map[string]*sheetLooks // by lower-cased sheet
	book                  *sharedBook

	reads *reading
	told  *reading // where reads is not known: what is there to be told (see readsNow)
	// slow says why typed cells are not quick here: "" when they are.
	slow string
}

// factsOf works out what is known of a workbook, once.
func (st *State) factsOf() (*facts, error) {
	st.factsMu.Lock()
	defer st.factsMu.Unlock()
	if st.facts != nil {
		return st.facts, nil
	}
	wb, err := st.Grid()
	if err != nil {
		return nil, err
	}
	data, err := st.Data()
	if err != nil {
		return nil, err
	}
	s := &StreamEditor{wb: wb}
	if err := s.openParts(data); err != nil {
		return nil, err
	}
	f := &facts{zr: s.zr, data: s.data, p: s.p, wbPath: s.wbPath, parts: s.parts, tables: s.tables, prefixed: s.prefixed()}
	f.recs, _, _ = rawRecords(s.data)
	f.stylesPart, f.themePart = s.styleParts()
	switch {
	case &s.data[0] != &data[0]:
		f.slow = "its package has to be put right first" // parts split or added
	case f.prefixed:
		f.slow = "its sheets are written with a prefix"
	case wb.Linked != nil:
		f.slow = "it links to another workbook"
	case s.anySpills() || s.anyLegacy() || s.anyWhatIf():
		f.slow = "it holds array formulas"
	case f.stylesPart == "":
		f.slow = "it has no styles"
	}
	if f.slow == "" {
		// What Excel would refuse of the file as it is, a save puts right.
		if fixed, _, err := Guard(data, data); err != nil || len(fixed) != len(data) || &fixed[0] != &data[0] {
			f.slow = "its file has to be put right first"
		}
	}
	if f.slow == "" {
		if f.xfFmt, err = f.p.styles(f.stylesPart, &grid.Workbook{Formats: []grid.Format{{}}}); err != nil {
			return nil, err
		}
		st.gridMu.Lock()
		lays := st.lays
		st.gridMu.Unlock()
		if err := f.readStyles(wb, lays); err != nil {
			return nil, err
		}
		f.book = &sharedBook{}
		var quick bool
		if f.reads, quick = readingOf(s, st.reads); !quick {
			f.told, f.reads, f.slow = f.reads, nil, "it has a circular reference, or reads another workbook"
		}
	}
	st.facts, st.reads = f, nil
	return f, nil
}

// Known is a State whose facts are worked out, or being so: the first typed
// cell then is as quick as the next.
func (st *State) Warm() { _, _ = st.factsOf() }

// openParts reads the parts of a package an edit looks at.
func (s *StreamEditor) openParts(data []byte) (err error) {
	if data, err = splitNotes(withStyles(data)); err != nil {
		return err
	}
	return s.openZip(data)
}

func (s *StreamEditor) openZip(data []byte) (err error) {
	s.data = data
	if s.zr, err = zip.NewReader(bytes.NewReader(data), int64(len(data))); err != nil {
		return fmt.Errorf("not an xlsx file: %w", err)
	}
	s.p = &pkg{files: map[string]*zip.File{}}
	for _, zf := range s.zr.File {
		s.p.files[strings.ToLower(zf.Name)] = zf
	}
	if s.wbPath, _, s.parts, err = s.p.workbookParts(); err != nil {
		return err
	}
	s.tables = nil
	for _, name := range slices.Sorted(maps.Keys(s.parts)) {
		for _, t := range s.p.sheetParts(s.parts[name]).tables {
			s.tables = append(s.tables, tableSource{sheet: name, tablePart: t})
		}
	}
	return nil
}

// styleParts are the workbook's styles and theme parts.
func (s *StreamEditor) styleParts() (styles, theme string) {
	rels, err := s.p.rels(path.Join(path.Dir(s.wbPath), "_rels", path.Base(s.wbPath)+".rels"), path.Dir(s.wbPath))
	if err != nil {
		return "", ""
	}
	for _, r := range rels {
		switch {
		case strings.HasSuffix(r.Type, "/styles"):
			styles = r.Target
		case strings.HasSuffix(r.Type, "/theme"):
			theme = r.Target
		}
	}
	return styles, theme
}

// sheetLooks are the styles of a sheet's rows and cells as its part has them,
// all of them, in little room.
type sheetLooks struct {
	cols []colLook
	rows []lineLook // by row, from 1
	over map[[2]int]int32
}

type lineLook struct {
	style  int32 // -1: none
	height string
	cells  []int32 // by column, from 1; -1: no cell there
}

// empty is one to read the rows that follow into, where l is read.
func (l *sheetLooks) empty() *sheetLooks {
	if l == nil {
		return nil
	}
	return &sheetLooks{}
}

// begin has what is read next be of a row. It tells whether that comes after
// those read.
func (l *sheetLooks) begin(row int, tag xml.StartElement) bool {
	if row <= len(l.rows) {
		return false
	}
	for len(l.rows) < row {
		l.rows = append(l.rows, lineLook{style: -1})
	}
	x := &l.rows[row-1]
	if truthy(attr(tag, "customFormat")) {
		n, _ := strconv.Atoi(attr(tag, "s"))
		x.style = int32(n)
	}
	if truthy(attr(tag, "customHeight")) {
		x.height = attr(tag, "ht")
	}
	return true
}

// take adds the rows that follow, row 1 of o being the one after base.
func (l *sheetLooks) take(o *sheetLooks, base int) {
	if l == nil {
		return
	}
	for len(l.rows) < base {
		l.rows = append(l.rows, lineLook{style: -1})
	}
	l.rows = append(l.rows, o.rows...)
}

// readStyles takes the styles of the sheets' cells from their layouts, or reads
// them.
func (f *facts) readStyles(wb *grid.Workbook, lays map[string]*layout) error {
	f.looks = map[string]*sheetLooks{}
	for _, sh := range wb.Sheets {
		if l := lays[sh.Name]; l != nil && l.looks != nil {
			f.looks[strings.ToLower(sh.Name)] = l.looks
			continue
		}
		zf := f.p.files[strings.ToLower(f.parts[sh.Name])]
		if zf == nil {
			return errors.New("missing part " + f.parts[sh.Name])
		}
		r, err := zf.Open()
		if err != nil {
			return err
		}
		l := &sheetLooks{}
		l.cols, err = eachLook(r, func(row int, rl *rowLook, cells []int32) {
			for len(l.rows) < row {
				l.rows = append(l.rows, lineLook{style: -1})
			}
			l.rows[row-1] = lineLook{style: int32(rl.style), height: rl.height, cells: slices.Clone(cells)}
		})
		r.Close()
		if err != nil {
			return err
		}
		f.looks[strings.ToLower(sh.Name)] = l
	}
	return nil
}

// rowsOf gives the looks of the rows wanted, as readLooks does.
func (l *sheetLooks) rowsOf(want map[int]bool) *partLooks {
	out := &partLooks{cols: l.cols, rows: map[int]*rowLook{}}
	for row := range want {
		var rl *rowLook
		if row >= 1 && row <= len(l.rows) {
			x := l.rows[row-1]
			rl = &rowLook{style: int(x.style), height: x.height, cells: make(map[int]int, len(x.cells))}
			for i, id := range x.cells {
				if id >= 0 {
					rl.cells[i+1] = int(id)
				}
			}
			out.rows[row] = rl
		}
	}
	for pos, id := range l.over {
		if !want[pos[0]] {
			continue
		}
		rl := out.rows[pos[0]]
		if rl == nil {
			rl = &rowLook{style: -1, cells: map[int]int{}}
			out.rows[pos[0]] = rl
		}
		if id < 0 {
			delete(rl.cells, pos[1])
		} else {
			rl.cells[pos[1]] = int(id)
		}
	}
	return out
}

// with lays cells' styles over a sheet's (-1: no cell there any more).
func (l *sheetLooks) with(cells map[[2]int]int32) *sheetLooks {
	out := &sheetLooks{cols: l.cols, rows: l.rows, over: maps.Clone(l.over)}
	if out.over == nil {
		out.over = make(map[[2]int]int32, len(cells))
	}
	maps.Copy(out.over, cells)
	if len(out.over) > 2000 { // looked through at every edit
		rows := slices.Clone(out.rows)
		own := map[int]bool{}
		for pos, id := range out.over {
			for len(rows) < pos[0] {
				rows = append(rows, lineLook{style: -1})
			}
			rl := &rows[pos[0]-1]
			if !own[pos[0]] {
				own[pos[0]], rl.cells = true, slices.Clone(rl.cells)
			}
			for len(rl.cells) < pos[1] {
				rl.cells = append(rl.cells, -1)
			}
			rl.cells[pos[1]-1] = id
		}
		out.rows, out.over = rows, nil
	}
	return out
}

// reading tells which formulas read which cells, kept: of all of a workbook's
// formulas, as they were read in one go, with those written since in own, which
// has an index of its own.
type reading struct {
	rs *resolver
	*readAll
	acyclic bool                    // known to have no circular reference
	own     map[cellKey]*ownFormula // nil: no formula there any more
	ownX    *depIndex
	ownAt   []cellKey
	outside bool // one of own reads another workbook
}

type ownFormula struct {
	calc          string
	refs          []formula.Ref
	always, loose bool
}

func newDepIndex() *depIndex {
	return &depIndex{cells: map[cellKey][]int{}, columns: map[cellKey]*rowTree{}, wide: map[string]map[grid.Range][]int{}}
}

// readingOf is what the formulas of a workbook as opened read: was, where that
// says it. quick is false where a typed cell needs more than this knows.
func readingOf(s *StreamEditor, was *reading) (r *reading, quick bool) {
	rs, list := s.resolver(), s.formulasRead()
	setCalc(list, rs)
	if was.tells(list, rs) {
		r = was.on(rs)
	} else {
		r = readThem(list, rs)
		var wg sync.WaitGroup
		wg.Go(r.index)
		r.acyclic = !r.linked && !r.cyclic(list, s.arraysNow)
		wg.Wait()
	}
	r.settle()
	if rs.told == nil {
		rs.told = &toldReads{}
	}
	return r, !r.linked && !r.outside && r.acyclic
}

// readsNow is what the workbook's formulas read, whatever it holds; what is
// known for typing says it, where that is known.
func (st *State) readsNow() (*reading, error) {
	f, err := st.factsOf()
	if err != nil {
		return nil, err
	}
	if f.reads != nil {
		return f.reads, nil
	}
	st.factsMu.Lock()
	defer st.factsMu.Unlock()
	if f.told == nil {
		wb, err := st.Grid()
		if err != nil {
			return nil, err
		}
		s := &StreamEditor{wb: wb, p: f.p, zr: f.zr, data: f.data, wbPath: f.wbPath, parts: f.parts, tables: f.tables}
		f.told, _ = readingOf(s, st.reads)
	}
	return f.told, nil
}

// Reads is what the formula of a cell reads: whole is false when it may read
// more, which only computing it tells (OFFSET, INDIRECT), or reads another
// workbook. No formula reads nothing.
func (st *State) Reads(sheet string, row, col int) (refs []formula.Ref, whole bool) {
	wb, err := st.Grid()
	if err != nil {
		return nil, false
	}
	sh := wb.Sheet(sheet)
	if sh == nil {
		return nil, true
	}
	c := sh.At(row, col)
	if c == nil || c.Formula == "" {
		return nil, true
	}
	r, err := st.readsNow()
	if err != nil {
		return nil, false
	}
	at := keyOf(sheet, row, col)
	f := &formulaAt{sheet: sh.Name, row: row, col: col, text: c.Formula, calc: r.calcAt(at)}
	o := r.formula(f)
	return o.refs, !o.always && !o.loose && !r.rs.linked(calcOf(f), sh.Name)
}

// ReadBy are the formulas that read a cell, and those of which it cannot be
// told whether they do.
func (st *State) ReadBy(sheet string, row, col int) (readers, perhaps []CellAt, err error) {
	r, err := st.readsNow()
	if err != nil {
		return nil, nil, err
	}
	add := func(to *[]CellAt, k cellKey) { *to = append(*to, CellAt{k.sheet, k.row, k.col}) }
	k := keyOf(sheet, row, col)
	base := &walk{x: r.x, found: func(id int) {
		if _, over := r.own[r.keys[id]]; !over {
			add(&readers, r.keys[id])
		}
	}}
	base.readers(k)
	for _, id := range r.x.always {
		if _, over := r.own[r.keys[id]]; !over {
			add(&perhaps, r.keys[id])
		}
	}
	if r.ownX != nil {
		(&walk{x: r.ownX, found: func(id int) { add(&readers, r.ownAt[id]) }}).readers(k)
		for _, id := range r.ownX.always {
			add(&perhaps, r.ownAt[id])
		}
	}
	return readers, perhaps, nil
}

// formula is what one formula reads, as computeResults has it.
func (r *reading) formula(f *formulaAt) *ownFormula {
	o := &ownFormula{calc: calcOf(f)}
	d := formula.DepsOf(o.calc)
	var ok bool
	if o.refs, ok = r.rs.ranges(f.sheet, f.row, f.col, d, 0); !ok {
		o.refs, ok = r.rs.tableRanges(f, d)
	}
	o.always = !ok
	_, whole := r.rs.readsOf(f, o.calc)
	o.loose = !whole
	return o
}

// calcAt is the text computed for the formula at a cell, if it is known.
func (r *reading) calcAt(k cellKey) string {
	if o, ok := r.own[k]; ok {
		if o == nil {
			return ""
		}
		return o.calc
	}
	if id, ok := r.at[k]; ok {
		return r.calc[id]
	}
	return ""
}

// anyLoose tells whether some formula may read more than can be told of it.
func (r *reading) anyLoose() bool {
	for _, o := range r.own {
		if o != nil && o.loose {
			return true
		}
	}
	for id := range r.loose {
		if _, gone := r.own[r.keys[id]]; !gone {
			return true
		}
	}
	return false
}

// with is the reading once formulas were written, or written over (nil).
func (r *reading) with(fs map[cellKey]*formulaAt) *reading {
	if len(fs) == 0 {
		return r
	}
	out := *r
	out.acyclic = false // until it is seen that it is
	out.own = maps.Clone(r.own)
	if out.own == nil {
		out.own = map[cellKey]*ownFormula{}
	}
	for k, f := range fs {
		if f == nil {
			if _, had := r.at[k]; had {
				out.own[k] = nil
			} else {
				delete(out.own, k)
			}
			continue
		}
		out.own[k] = r.formula(f)
		out.outside = out.outside || r.rs.linked(calcOf(f), f.sheet)
	}
	out.ownX, out.ownAt = newDepIndex(), nil
	for k, o := range out.own {
		if o == nil {
			continue
		}
		id := len(out.ownAt)
		out.ownAt = append(out.ownAt, k)
		if o.always {
			out.ownX.always = append(out.ownX.always, id)
			continue
		}
		for _, ref := range o.refs {
			out.ownX.add(id, ref.Sheet, ref.Range)
		}
	}
	return &out
}

// reached are the formulas that read what changed, however far, and those
// written, in no order. at gives the formula at a cell.
func (r *reading) reached(changed map[cellKey]string, isFormula func(cellKey) bool) map[cellKey]bool {
	must := map[cellKey]bool{}
	var queue []cellKey
	reach := func(k cellKey) {
		if !must[k] {
			must[k] = true
			queue = append(queue, k)
		}
	}
	for k := range changed {
		if isFormula(k) {
			reach(k)
		} else {
			queue = append(queue, k)
		}
	}
	base := &walk{x: r.x, found: func(id int) {
		if _, over := r.own[r.keys[id]]; !over {
			reach(r.keys[id])
		}
	}}
	for _, id := range r.x.always {
		base.found(id)
	}
	walks := []*walk{base}
	if r.ownX != nil {
		own := &walk{x: r.ownX, found: func(id int) { reach(r.ownAt[id]) }}
		for _, id := range r.ownX.always {
			own.found(id)
		}
		walks = append(walks, own)
	}
	for len(queue) > 0 {
		k := queue[0]
		queue = queue[1:]
		for _, w := range walks {
			w.readers(k)
		}
	}
	return must
}

// walk finds readers in an index that others use too: depIndex.readers drops
// what it gave, and walk notes it.
type walk struct {
	x     *depIndex
	found func(id int)
	nodes map[treeNode]bool
	wide  map[string]map[grid.Range]bool
}

type treeNode struct {
	t    *rowTree
	node int
}

func (w *walk) readers(k cellKey) {
	for _, id := range w.x.cells[k] {
		w.found(id)
	}
	if t := w.x.columns[cellKey{k.sheet, 0, k.col}]; t != nil {
		if w.nodes == nil {
			w.nodes = map[treeNode]bool{}
		}
		node, nlo, nhi := 1, 1, rowSpan
		for {
			if ids := t.nodes[node]; len(ids) > 0 && !w.nodes[treeNode{t, node}] {
				w.nodes[treeNode{t, node}] = true
				for _, id := range ids {
					w.found(id)
				}
			}
			if nlo == nhi {
				break
			}
			mid := (nlo + nhi) / 2
			if k.row <= mid {
				node, nhi = 2*node, mid
			} else {
				node, nlo = 2*node+1, mid+1
			}
		}
	}
	for rg, ids := range w.x.wide[k.sheet] {
		if !rg.Contains(k.row, k.col) || w.wide[k.sheet][rg] {
			continue
		}
		if w.wide == nil {
			w.wide = map[string]map[grid.Range]bool{}
		}
		if w.wide[k.sheet] == nil {
			w.wide[k.sheet] = map[grid.Range]bool{}
		}
		w.wide[k.sheet][rg] = true
		for _, id := range ids {
			w.found(id)
		}
	}
}

// toldReads keeps what formulas read, by their text: the same few thousand
// around a cell are asked again whenever somebody types there. What it gives is
// shared, for reading only.
type toldReads struct {
	mu    sync.Mutex
	deps  map[string]formula.Deps
	value map[toldAt]toldRefs
}

type toldAt struct {
	at   cellKey
	text string
}

type toldRefs struct {
	refs  []formula.Ref
	whole bool
}

// toldMost bounds what is kept, for a workbook edited all day.
const toldMost = 50000

func (t *toldReads) reads(rs *resolver, f *formulaAt, text string) ([]formula.Ref, bool) {
	k := toldAt{keyOf(f.sheet, f.row, f.col), text}
	t.mu.Lock()
	r, ok := t.value[k]
	t.mu.Unlock()
	if !ok {
		r.refs, r.whole = rs.readsOf(f, text)
		t.mu.Lock()
		if len(t.value) >= toldMost || t.value == nil {
			t.value = map[toldAt]toldRefs{}
		}
		t.value[k] = r
		t.mu.Unlock()
	}
	return r.refs, r.whole
}

func (rs *resolver) depsOf(text string) formula.Deps {
	t := rs.told
	if t == nil {
		return formula.DepsOf(text)
	}
	t.mu.Lock()
	d, ok := t.deps[text]
	t.mu.Unlock()
	if !ok {
		d = formula.DepsOf(text)
		t.mu.Lock()
		if len(t.deps) >= toldMost || t.deps == nil {
			t.deps = map[string]formula.Deps{}
		}
		t.deps[text] = d
		t.mu.Unlock()
	}
	return d
}
