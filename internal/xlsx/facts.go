package xlsx

import (
	"archive/zip"
	"bytes"
	"errors"
	"fmt"
	"maps"
	"path"
	"slices"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/fault"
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
	// drawn are the cells the charts in the house style read: what is typed there
	// may change how they are drawn (settleCharts), which takes writing the file.
	drawn []drawnCells
	// rowless: data and p are the package without the rows of its sheets (see
	// thin_next.go). thin is that, made of one with rows, whose sheets' beginnings and
	// ends are ends, by lower-cased part, where they are known.
	rowless bool
	thin    *thinPart
	ends    map[string][2][]byte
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
	wb, lays, err := st.laid()
	if err != nil {
		return nil, err
	}
	data, rowless, err := st.side()
	if err != nil {
		return nil, err
	}
	s := &StreamEditor{wb: wb}
	if err := s.openParts(data); err != nil {
		return nil, err
	}
	f := &facts{zr: s.zr, data: s.data, p: s.p, wbPath: s.wbPath, parts: s.parts, tables: s.tables, prefixed: s.prefixed(), rowless: rowless, thin: &thinPart{}}
	f.recs, _, _ = rawRecords(s.data)
	f.stylesPart, f.themePart = s.styleParts()
	switch {
	case &s.data[0] != &data[0]:
		f.slow = "its package has to be put right first" // parts split or added
	case f.prefixed:
		f.slow = "its sheets are written with a prefix"
	case editLimit(wb) != nil:
		f.slow = "a part of the file is broken"
	case wb.Respelled:
		f.slow = "its sheets are not written as Excel writes them"
	case wb.Iterate || wb.PrecisionAsDisplayed:
		f.slow = "it uses Excel calculation settings"
	case wb.Linked != nil:
		f.slow = "it links to another workbook"
	case !s.spillsRest() || s.anyLegacy() || s.anyWhatIf():
		f.slow = "it holds array formulas"
	case f.p.files["xl/featurepropertybag/featurepropertybag.xml"] != nil:
		f.slow = "the check boxes on its cells need the rows for comparison"
	case f.stylesPart == "":
		f.slow = "it has no styles"
	}
	if f.slow == "" && !st.isSound() {
		// What Excel would refuse of the file as it is, a save puts right.
		if fixed, _, err := Guard(data, data); err != nil || len(fixed) != len(data) || &fixed[0] != &data[0] {
			f.slow = "its file has to be put right first"
		}
	}
	if f.slow == "" {
		if f.drawn = f.p.houseReads(); len(f.drawn) > 0 {
			// Charts a hand in Excel left untrue are put right by the next save, whatever it is of.
			var book *grid.Workbook
			if rowless {
				book = wb
			}
			if as, err := settleChartsOf(data, data, book, book, nil, nil); err != nil || !bytes.Equal(as, data) {
				f.slow = "its charts have to be put right first"
			}
		}
	}
	if f.slow == "" {
		if f.xfFmt, err = f.p.styles(f.stylesPart, &grid.Workbook{Formats: []grid.Format{{}}}); err != nil {
			return nil, err
		}
		if err := f.readStyles(wb, lays); err != nil {
			return nil, err
		}
		if !rowless {
			f.noteEnds(lays)
		}
		f.book = &sharedBook{}
		var quick bool
		if f.reads, quick = readingOf(s, st.reads.Load(), st.still); !quick {
			f.told, f.reads, f.slow = f.reads, nil, "it has a circular reference, or reads another workbook"
		}
	}
	st.facts = f
	st.reads.Store(nil)
	return f, nil
}

// Known is a State whose facts are worked out, or being so: the first typed
// cell then is as quick as the next.
func (st *State) Warm() { _, _ = st.factsOf() }

// openParts reads the parts of a package an edit looks at.
func (s *StreamEditor) openParts(data []byte) (err error) {
	if bytes.HasPrefix(data, oleMagic) {
		return errCompound
	}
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
	// clean: they are without what a save leaves out (see thinSheet.kept).
	clean bool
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
func (l *sheetLooks) begin(row int, attr func(name string) string) bool {
	if row <= len(l.rows) || row > grid.MaxRows {
		return false
	}
	for len(l.rows) < row {
		l.rows = append(l.rows, lineLook{style: -1})
	}
	x := &l.rows[row-1]
	if truthy(attr("customFormat")) {
		n, _ := strconv.Atoi(attr("s"))
		x.style = int32(n)
	}
	if truthy(attr("customHeight")) {
		if ht := attr("ht"); !noHeight(ht) { // one dragged shut gives new rows no height
			x.height = ht
		}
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
		return out.flat()
	}
	return out
}

// reading tells which formulas read which cells, kept: of all of a workbook's
// formulas, as they were read in one go, with those written since laid over them.
type reading struct {
	rs *resolver
	*readAll
	acyclic bool        // known to have no circular reference
	laid    []*ownLayer // the last written last
	outside bool        // one of them reads another workbook
}

// ownLayer are formulas written, with an index of their own. An edit makes the
// last layer again with what it wrote, and lays another over one grown large.
type ownLayer struct {
	own map[cellKey]*ownFormula // nil: no formula there any more
	x   *depIndex
	at  []cellKey
}

// A layer is grown large from ownMost formulas; over layersMost of them all is
// read anew.
var ownMost = 500

const layersMost = 8

// over tells whether a cell was written in one of the layers from n on.
func (r *reading) over(k cellKey, n int) bool {
	for _, l := range r.laid[n:] {
		if _, ok := l.own[k]; ok {
			return true
		}
	}
	return false
}

// written calls fn for every cell in the layers, with what stands there.
func (r *reading) written(fn func(k cellKey, o *ownFormula)) {
	for n, l := range r.laid {
		for k, o := range l.own {
			if !r.over(k, n+1) {
				fn(k, o)
			}
		}
	}
}

// walks find the readers of a cell in all there is, and always those of which
// it cannot be told whether they are.
func (r *reading) walks(found, always func(cellKey)) []*walk {
	from := func(n int, x *depIndex, at []cellKey) *walk {
		in := func(fn func(cellKey)) func(int) {
			return func(id int) {
				if !r.over(at[id], n) {
					fn(at[id])
				}
			}
		}
		for _, id := range x.always {
			in(always)(id)
		}
		return &walk{x: x, found: in(found)}
	}
	out := []*walk{from(0, r.x, r.keys)}
	for n, l := range r.laid {
		out = append(out, from(n+1, l.x, l.at))
	}
	return out
}

type ownFormula struct {
	calc          string
	refs          []formula.Ref
	always, loose bool
}

func newDepIndex() *depIndex {
	return &depIndex{columns: map[cellKey]*rowReaders{}, wide: map[string]map[grid.Range][]int{}}
}

// readingOf is what the formulas of a workbook as opened read: was, where that
// says it. quick is false where a typed cell needs more than this knows.
func readingOf(s *StreamEditor, was *reading, still bool) (r *reading, quick bool) {
	rs := s.resolver()
	var list []*formulaAt
	if still = still && was != nil && !(was.rs.moved && was.spans) && was.rs.same(rs); !still {
		list = s.formulasRead()
		setCalc(list, rs)
	}
	if still || was.tells(list, rs) {
		r = was.on(rs)
	} else {
		r = readThem(list, rs)
		var wg fault.Group
		wg.Go("indexing formulas", r.index)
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
		f.told, _ = readingOf(s, st.reads.Load(), st.still)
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
	if _, ok := sh.WhatIfAt(row, col); ok {
		return nil, false
	} // the model can read anything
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
	for _, w := range r.walks(func(k cellKey) { add(&readers, k) }, func(k cellKey) { add(&perhaps, k) }) {
		w.readers(k)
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
	for _, l := range slices.Backward(r.laid) {
		if o, ok := l.own[k]; ok {
			if o == nil {
				return ""
			}
			return o.calc
		}
	}
	if id, ok := r.at[k]; ok {
		return r.calc[id]
	}
	return ""
}

// anyLoose tells whether some formula may read more than can be told of it.
func (r *reading) anyLoose() bool {
	any := false
	r.written(func(_ cellKey, o *ownFormula) { any = any || o != nil && o.loose })
	for id := range r.loose {
		any = any || !r.over(r.keys[id], 0)
	}
	return any
}

// with is the reading once formulas were written, or written over (nil).
func (r *reading) with(fs map[cellKey]*formulaAt) *reading {
	if len(fs) == 0 {
		return r
	}
	out := *r
	out.acyclic = false // until it is seen that it is
	top := &ownLayer{x: newDepIndex()}
	under := r.laid
	if n := len(under) - 1; n >= 0 && len(under[n].own) < ownMost {
		top.own, under = maps.Clone(under[n].own), under[:n:n]
	} else {
		top.own, under = make(map[cellKey]*ownFormula, len(fs)), slices.Clip(under)
	}
	out.laid = under
	for k, f := range fs {
		if f == nil {
			if _, had := r.at[k]; had || out.over(k, 0) {
				top.own[k] = nil
			} else {
				delete(top.own, k)
			}
			continue
		}
		top.own[k] = r.formula(f)
		out.outside = out.outside || r.rs.linked(calcOf(f), f.sheet)
	}
	out.laid = append(under, top)
	for k, o := range top.own {
		if o == nil {
			continue
		}
		id := len(top.at)
		top.at = append(top.at, k)
		if o.always {
			top.x.always = append(top.x.always, id)
			continue
		}
		for _, ref := range o.refs {
			top.x.add(id, ref.Sheet, ref.Range)
		}
	}
	top.x.ready()
	return &out
}

// reached are the formulas that read what changed, however far, and those
// written, in no order. at gives the formula at a cell.
func (r *reading) reached(changed *Marks, at func(cellKey) *formulaAt) map[cellKey]bool {
	must := map[cellKey]bool{}
	var queue []cellKey
	reach := func(k cellKey) {
		if !must[k] {
			must[k] = true
			queue = append(queue, k)
		}
	}
	for k := range changed.all() {
		if at(k) != nil {
			reach(k)
		} else {
			queue = append(queue, k)
		}
	}
	walks := r.walks(func(k cellKey) {
		if f := at(k); f != nil && !r.rs.shapeOnly(f, nil) {
			reach(k)
		}
	}, reach)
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
	taken map[*rowReaders]*unread
	wide  map[string]map[grid.Range]bool
}

func (w *walk) readers(k cellKey) {
	if t := w.x.columns[cellKey{k.sheet, 0, k.col}]; t != nil {
		if w.taken[t] == nil {
			if w.taken == nil {
				w.taken = map[*rowReaders]*unread{}
			}
			w.taken[t] = &unread{}
		}
		t.readers(k.row, w.taken[t], w.found)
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
