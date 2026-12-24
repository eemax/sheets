package xlsx

import (
	"bytes"
	"fmt"
	"maps"
	"math"
	"slices"
	"sort"
	"strconv"
	"strings"
	"sync"

	"github.com/eemax/sheets/internal/grid"
)

// Typing into the cells of a held workbook, quickly. The edit is the streaming
// editor's, decision for decision; what makes it quick is that nothing known
// is worked out again (see facts.go), and that the file is not written until
// somebody asks for it. The next state is given its cells and facts from what
// the edit worked out; Data writes the file, the edits since the last one
// written in one go, to the byte as saving after each would have left it.
//
// What a typed cell seldom does (a table takes in a row, a group of
// filled-down formulas is broken up) is saved as ever: work out, write, read
// again when asked.

// quickMost is how many cells an edit may write and still be laid over what
// was known, rather than known anew.
const quickMost = 2000

// quickEdit is an edit saved but not written.
type quickEdit struct {
	prev    *State
	wb      *grid.Workbook // after it
	edits   map[string]map[[2]int]*streamCell
	styles  map[string]map[[2]int]string // of every cell written
	results map[string]map[string]grid.Cell
	touched map[string][][2]int
	extent  map[string]grid.Range
	styling []byte // the styles part, where the edit added to it
	part    string // its name
	depth   int    // how many such edits stand one on the other, this one the last
}

// OpenState opens a held workbook for editing, as OpenAuto does a file.
func OpenState(path string, st *State) (*Auto, error) {
	var f *facts
	if st.factsMu.TryLock() { // else being worked out: who needs them waits
		f = st.facts
		st.factsMu.Unlock()
	}
	if f == nil && st != nil && st.rowless != nil { // sooner told than its file is written
		var err error
		if f, err = st.factsOf(); err != nil {
			return nil, err
		}
	}
	if f == nil || f.slow != "" {
		data, err := st.now()
		if err != nil {
			return nil, err
		}
		a, err := OpenAuto(path, data)
		if err == nil && a.s != nil {
			a.s.st = st
		}
		return a, err
	}
	wb, err := st.Grid()
	if err != nil {
		return nil, err
	}
	if wb.Resolver != nil {
		if wb, err = st.Cells(); err != nil { // reading a cell may work it out
			return nil, err
		}
	} else {
		w := *wb
		wb = &w
	}
	wb.Path = path
	s := newStream(path)
	s.st, s.wb, s.laid, s.shared = st, wb, st.layouts, true
	s.useFacts(f)
	return &Auto{path: path, s: s}, nil
}

func (s *StreamEditor) useFacts(f *facts) {
	s.facts, s.zr, s.data, s.p, s.wbPath, s.parts, s.tables = f, f.zr, f.data, f.p, f.wbPath, f.parts, f.tables
	if f.slow == "" {
		s.known = &knownFormulas{s: s, reads: f.reads, seen: map[cellKey]*formulaAt{}}
	}
}

// settle has the editor work on the workbook's file itself, written now if it
// was not: what copies its parts needs them.
func (s *StreamEditor) settle() error {
	if s.st == nil || s.facts == nil {
		return nil
	}
	data, err := s.st.now()
	if err != nil {
		return err
	}
	if len(s.data) > 0 && &s.data[0] == &data[0] {
		return nil
	}
	return s.openZip(data)
}

// mayBeQuick tells whether what was edited so far is typed cells alone.
func (s *StreamEditor) mayBeQuick() bool {
	if s.st == nil || s.laysOut || len(s.ops)+len(s.specs)+len(s.expand) > 0 || len(s.changed) == 0 || len(s.changed) > quickMost {
		return false
	}
	if s.facts == nil {
		f, err := s.st.factsOf()
		if err != nil || f.slow != "" {
			return false
		}
		s.useFacts(f)
	}
	return s.facts.slow == ""
}

// knownFormulas are a held workbook's formulas, made as they are asked for.
type knownFormulas struct {
	s     *StreamEditor
	reads *reading
	seen  map[cellKey]*formulaAt // nil: none there
}

func (k *knownFormulas) reached(changed map[cellKey]string) map[cellKey]bool {
	return k.reads.with(k.written()).reached(changed, func(at cellKey) bool { return k.at(at) != nil })
}

// written are the formulas this session wrote, or wrote over (nil).
func (k *knownFormulas) written() map[cellKey]*formulaAt {
	out := map[cellKey]*formulaAt{}
	for at := range k.s.changed {
		if f := k.at(at); f != nil || k.reads.calcAt(at) != "" {
			out[at] = f
		}
	}
	return out
}

// at is the formula of a cell as it is now (see formulasNow).
func (k *knownFormulas) at(at cellKey) *formulaAt {
	if f, ok := k.seen[at]; ok {
		return f
	}
	f := k.make(at)
	k.seen[at] = f
	return f
}

func (k *knownFormulas) make(at cellKey) *formulaAt {
	sh := k.s.wb.Sheet(at.sheet)
	if sh == nil {
		return nil
	}
	var old *formulaAt
	if c := sh.At(at.row, at.col); c != nil && c.Formula != "" {
		cell := k.s.wb.AsRead(sh, at.row, at.col, c)
		old = &formulaAt{sheet: sh.Name, row: at.row, col: at.col, text: cell.Formula, pending: cell.Pending, stored: valueOf(cell), staleRes: staleOf(cell), unprefixed: cell.Unprefixed,
			calc: k.reads.calcAt(at)}
	}
	e := k.s.edits[at.sheet][[2]int{at.row, at.col}]
	switch {
	case e == nil:
		return old
	case e.v.Formula == "":
		return nil
	}
	f := &formulaAt{sheet: sh.Name, row: at.row, col: at.col, text: e.v.Formula, pending: true, written: true}
	f.notePrior(old)
	f.calc = k.reads.rs.calcText(f)
	return f
}

// pending are the formulas without a result, which every save works out as
// far as it can.
func (k *knownFormulas) pending() []cellKey {
	if k.s.wb.Resolver == nil {
		return nil
	}
	var out []cellKey
	for _, sh := range k.s.wb.Sheets {
		lower := strings.ToLower(sh.Name)
		sh.Each(sh.Used(), func(r, c int, x *grid.Cell) {
			if x.Formula != "" && k.s.wb.AsRead(sh, r, c, x).Pending {
				out = append(out, cellKey{lower, r, c})
			}
		})
	}
	return out
}

// sharedBook is the style book of the states a workbook goes through without
// new styles: one edit at a time has it, others make their own.
type sharedBook struct {
	mu sync.Mutex
	sb *styleBook
}

func (b *sharedBook) take() *styleBook {
	b.mu.Lock()
	defer b.mu.Unlock()
	sb := b.sb
	b.sb = nil
	return sb
}

func (b *sharedBook) give(sb *styleBook) {
	b.mu.Lock()
	defer b.mu.Unlock()
	if b.sb == nil {
		b.sb = sb
	} else {
		sb.close()
	}
}

// styleBook opens the workbook's styles, for giving cells formats.
func (s *StreamEditor) styleBook(stylesPart, themePart string) (*styleBook, error) {
	if s.facts != nil && s.facts.book != nil {
		if sb := s.facts.book.take(); sb != nil {
			return sb, nil
		}
	}
	styles, err := s.p.read(stylesPart)
	if err != nil {
		return nil, err
	}
	var theme []byte
	if themePart != "" {
		theme, _ = s.p.read(themePart)
	}
	return newStyleBook(styles, theme)
}

// doneWith puts a style book back where the next edit finds it, or closes it.
func (s *StreamEditor) doneWith(sb *styleBook) {
	if sb == nil {
		return
	}
	if s.facts != nil && s.facts.book != nil && !sb.changed && !sb.x.changed {
		s.facts.book.give(sb)
		return
	}
	sb.close()
}

// next is the state after the edits worked out, when they are typed cells
// alone; nil when the file has to be written to know it.
func (s *StreamEditor) next(pl *savePlan) (*State, error) {
	f := s.facts
	q := &quickEdit{prev: s.st, edits: map[string]map[[2]int]*streamCell{}, styles: map[string]map[[2]int]string{}, results: s.res.results, touched: s.res.touched,
		extent: maps.Clone(s.extent), styling: pl.stylesXML, part: f.stylesPart}
	now := *f
	now.looks = maps.Clone(f.looks)
	formats := []grid.Format(nil)
	if pl.stylesXML != nil {
		p := *f.p
		p.now = maps.Clone(f.p.now)
		if p.now == nil {
			p.now = map[string][]byte{}
		}
		p.now[strings.ToLower(f.stylesPart)] = pl.stylesXML
		w := &grid.Workbook{Formats: []grid.Format{{}}}
		var err error
		if now.xfFmt, err = p.styles(f.stylesPart, w); err != nil {
			return nil, err
		}
		if len(w.Formats) < len(s.wb.Formats) || !slices.Equal(w.Formats[:len(s.wb.Formats)], s.wb.Formats) {
			return nil, nil // the cells' formats are numbered otherwise now
		}
		formats = w.Formats
		now.p, now.book, now.thin = &p, &sharedBook{}, &thinPart{}
	}
	cells := map[string]map[[2]int]grid.Cell{}
	pending := false
	for _, sh := range s.wb.Sheets {
		k := strings.ToLower(sh.Name)
		edits := s.edits[k]
		if len(edits) == 0 {
			continue
		}
		for _, a := range sh.Arrays {
			for pos := range edits {
				if a.Contains(pos[0], pos[1]) {
					return nil, nil
				}
			}
		}
		if nl := pl.looks[k]; nl != nil && len(nl.cells)+len(nl.rows) > 0 {
			return nil, nil
		}
		styles, looks := s.settled(k, edits, pl.looks[k])
		q.edits[k], q.styles[k] = edits, styles
		now.looks[k] = f.looks[k].with(looks)
		made, held, err := s.readBack(sh.Name, edits, styles, now.xfFmt)
		if err != nil {
			return nil, err
		}
		if len(held) > 0 {
			return nil, nil // Excel would refuse it: the save says so
		}
		cells[k] = made
	}
	for k, res := range s.res.results {
		sh := s.wb.Sheet(k)
		if sh == nil {
			continue
		}
		if cells[k] == nil {
			cells[k] = map[[2]int]grid.Cell{}
		}
		for ref, v := range res {
			r, c, ok := grid.ParseCell(ref)
			if !ok {
				continue
			}
			if v.Kind == grid.Error && !classicErrors[v.Text] {
				return nil, nil // stored in a form of its own (see opens.go)
			}
			if _, written := s.edits[k][[2]int{r, c}]; written {
				continue
			}
			x := sh.At(r, c)
			if x == nil || x.Formula == "" {
				return nil, nil
			}
			cells[k][[2]int{r, c}] = withResult(s.wb.AsRead(sh, r, c, x), v)
		}
	}
	for _, d := range f.drawn {
		for pos := range cells[d.sheet] {
			if d.r.Contains(pos[0], pos[1]) {
				return nil, nil // a chart may be drawn otherwise now
			}
		}
	}
	wb := *s.wb
	wb.Path, wb.Size, wb.Resolver = "", 0, nil
	wb.Sheets = make([]*grid.Sheet, len(s.wb.Sheets))
	if formats != nil {
		wb.Formats = formats
	}
	for i, sh := range s.wb.Sheets {
		wb.Sheets[i] = sh
		if c := cells[strings.ToLower(sh.Name)]; len(c) > 0 {
			wb.Sheets[i] = sh.With(c)
			for _, x := range c {
				pending = pending || x.Pending
			}
		}
	}
	out := &wb
	if s.wb.Resolver != nil { // its cells are this session's own, worked on
		out = asRead(s.wb, &wb, cells)
	}
	if pending || s.wb.Resolver != nil && anyPending(out) {
		out.Resolver = &calc{wb: out}
	}
	q.wb = out
	if now.reads = f.reads.with(s.known.written()); now.reads != f.reads {
		now.reads.acyclic = f.reads.acyclic && !s.res.cycle
	}
	q.depth = 1
	s.st.mu.Lock()
	if s.st.quick != nil {
		q.depth += s.st.quick.depth
	}
	s.st.mu.Unlock()
	next := &State{quick: q, grid: out, lays: s.st.laidAs(now.looks)}
	if len(now.reads.laid) <= layersMost { // else read anew when next asked
		next.facts = &now
	}
	return next, nil
}

// settled is the style each written cell ends with, as rewriteSheet writes it,
// and what the part has at each then.
func (s *StreamEditor) settled(k string, edits map[[2]int]*streamCell, nl *newLooks) (map[[2]int]string, map[[2]int]int32) {
	want := map[int]bool{}
	for pos := range edits {
		want[pos[0]] = true
	}
	pl := s.facts.looks[k].rowsOf(want)
	styles, looks := map[[2]int]string{}, map[[2]int]int32{}
	for pos, e := range edits {
		id := pl.at(pos[0], pos[1])
		if nl != nil && nl.styles[pos] != "" {
			id, _ = strconv.Atoi(nl.styles[pos])
		}
		styles[pos], looks[pos] = strconv.Itoa(id), int32(id)
		if id == 0 && e.v.IsEmpty() {
			looks[pos] = -1 // no cell is written
		}
	}
	return styles, looks
}

// readBack writes the cells of a sheet and reads them, as a later reading of
// the file would.
func (s *StreamEditor) readBack(sheet string, edits map[[2]int]*streamCell, styles map[[2]int]string, xfFmt []uint16) (map[[2]int]grid.Cell, []Refusal, error) {
	at := slices.Collect(maps.Keys(edits))
	sort.Slice(at, func(i, j int) bool { return at[i][0] < at[j][0] || at[i][0] == at[j][0] && at[i][1] < at[j][1] })
	res := map[int]map[int]grid.Cell{}
	for ref, v := range s.res.results[strings.ToLower(sheet)] {
		if r, c, ok := grid.ParseCell(ref); ok && edits[[2]int{r, c}] != nil {
			if res[r] == nil {
				res[r] = map[int]grid.Cell{}
			}
			res[r][c] = v
		}
	}
	var b bytes.Buffer
	b.WriteString(`<worksheet xmlns:xml="http://www.w3.org/XML/1998/namespace"><sheetData>`)
	job, row := &sheetJob{sheet: sheet}, 0
	for _, pos := range at {
		if pos[0] != row {
			if row > 0 {
				b.WriteString("</row>")
			}
			row = pos[0]
			b.WriteString(`<row r="` + strconv.Itoa(row) + `">`)
		}
		b.Write(job.newCell(pos[0], pos[1], edits[pos], styles[pos], res[pos[0]]))
	}
	b.WriteString("</row></sheetData></worksheet>")
	scan := &sheetScan{sheet: sheet, styles: len(xfFmt)}
	scan.scan(b.Bytes())
	const part = "typed.xml"
	sh, p := grid.NewSheet(sheet), &pkg{now: map[string][]byte{part: b.Bytes()}}
	if _, err := p.worksheet(part, math.MaxInt, sh, &layout{spills: map[[2]int]grid.Range{}}, nil, xfFmt, nil, nil, nil); err != nil {
		return nil, nil, fmt.Errorf("reading what was typed: %w", err)
	}
	out := make(map[[2]int]grid.Cell, len(at))
	for _, pos := range at {
		out[pos] = sh.Get(pos[0], pos[1])
	}
	return out, scan.out, nil
}

// withResult is a formula's cell once a result is stored for it (see storeResult),
// as read back.
func withResult(c, v grid.Cell) grid.Cell {
	c.Kind, c.Num, c.Text, c.Bool = v.Kind, 0, "", false
	switch v.Kind {
	case grid.Number:
		if n := strconv.FormatFloat(v.Num, 'g', -1, 64); n == "NaN" || strings.HasSuffix(n, "Inf") {
			c.Kind, c.Text = grid.Error, "#NUM!"
		} else {
			c.Num = v.Num
		}
	case grid.Text, grid.Error:
		c.Text = v.Text
	case grid.Bool:
		c.Bool = v.Bool
	}
	c.Pending, c.Computed = v.Kind == grid.Empty || c.Unprefixed, false
	return c
}

func anyPending(wb *grid.Workbook) bool {
	for _, sh := range wb.Sheets {
		found := false
		sh.Each(sh.Used(), func(_, _ int, c *grid.Cell) { found = found || c.Pending })
		if found {
			return true
		}
	}
	return false
}

// asRead takes off the results a session worked out as it read, but where the
// save stored them.
func asRead(was, now *grid.Workbook, saved map[string]map[[2]int]grid.Cell) *grid.Workbook {
	for i, sh := range was.Sheets {
		back := map[[2]int]grid.Cell{}
		done := saved[strings.ToLower(sh.Name)]
		sh.Each(sh.Used(), func(r, c int, x *grid.Cell) {
			if _, ok := done[[2]int{r, c}]; !ok && x.Computed {
				v := was.AsRead(sh, r, c, x)
				v.Computed = false
				back[[2]int{r, c}] = v
			}
		})
		if len(back) > 0 {
			now.Sheets[i] = now.Sheets[i].With(back)
		}
	}
	return now
}

// write writes the file of a state whose edits were not: those since the last
// state written, laid over it in one pass.
func (q *quickEdit) write() ([]byte, error) {
	var data []byte
	steps := []*quickEdit{q}
	for data == nil {
		prev := steps[len(steps)-1].prev
		prev.mu.Lock()
		more := prev.quick
		if data = prev.data; prev.loose != nil {
			data = prev.loose
		}
		err := prev.err
		prev.mu.Unlock()
		if err != nil {
			return nil, err
		}
		if data == nil && more == nil {
			if data, err = prev.now(); err != nil {
				return nil, err
			}
		}
		if data == nil {
			steps = append(steps, more)
		}
	}
	s := newStream("")
	if err := s.openZip(data); err != nil {
		return nil, err
	}
	s.wb = q.wb
	res := calcResult{results: map[string]map[string]grid.Cell{}, touched: map[string][][2]int{}}
	pl := &savePlan{looks: map[string]*newLooks{}, styles: q.part}
	for _, st := range slices.Backward(steps) {
		for k, edits := range st.edits {
			if s.edits[k] == nil {
				s.edits[k], pl.looks[k] = map[[2]int]*streamCell{}, &newLooks{styles: map[[2]int]string{}}
			}
			maps.Copy(s.edits[k], edits)
			maps.Copy(pl.looks[k].styles, st.styles[k])
			for pos := range edits {
				delete(res.results[k], grid.CellName(pos[0], pos[1]))
			}
		}
		for k, r := range st.results {
			if res.results[k] == nil {
				res.results[k] = map[string]grid.Cell{}
			}
			maps.Copy(res.results[k], r)
		}
		for k, at := range st.touched {
			res.touched[k] = append(res.touched[k], at...)
		}
		maps.Copy(s.extent, st.extent)
		if st.styling != nil {
			pl.stylesXML = st.styling
		}
	}
	s.res = &res
	return s.write(pl)
}

// keep has the state's next edit find a style book open.
func (st *State) keep(sb *styleBook) {
	if st.facts != nil {
		st.facts.book.give(sb)
	} else {
		sb.close()
	}
}
