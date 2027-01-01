package xlsx

import (
	"bytes"
	"cmp"
	"fmt"
	"maps"
	"regexp"
	"runtime"
	"slices"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/engine"
	"github.com/eemax/sheets/internal/filter"
	"github.com/eemax/sheets/internal/formula"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"golang.org/x/text/collate"
	"golang.org/x/text/language"
)

// SortKey is a column to sort rows by.
type SortKey struct {
	Col  int // the sheet's column
	Desc bool
	// Language is whose alphabet its texts go by, as SortLanguage gives it; "" where none was named.
	Language string
}

// alphabets are the languages a sort knows the order of. Unicode's tables (CLDR) give it, as
// macOS has it, which Excel on the Mac is taken to go by (Excel itself was not asked): in Swedish Å, Ä, Ö after Z, Æ as Ä and Ø as Ö; in Danish
// and Norwegian Æ, Ø, Å, with Ä as Æ, Ö as Ø and aa as Å; in the three Ü as Y, É as E, and W a
// letter after V. Windows is known to differ in two: it has had W among the V's in Swedish, and
// takes aa for two letters in Norwegian. The library has no table for nb: nn has the same letters.
var alphabets = map[string]language.Tag{
	"": language.Und, "en": language.English, "sv": language.Swedish, "da": language.Danish, "nb": language.MustParse("nn"),
}

// localeWords is a language, with a script (Latn) and a country if need be.
var localeWords = regexp.MustCompile(`^[A-Za-z]{2}(?:[-_][A-Za-z]{4})?(?:[-_](?:[A-Za-z]{2}|[0-9]{3}))?$`)

// SortLanguage reads a language given for a sort: sv, da, nb or en, as it is or with a
// country (sv-SE); no and nn are nb's order too. "" stays "".
func SortLanguage(word string) (string, error) {
	lang, _, _ := strings.Cut(strings.ReplaceAll(strings.ToLower(word), "_", "-"), "-")
	if word != "" && !localeWords.MatchString(word) {
		lang = "?"
	}
	if lang == "no" || lang == "nn" {
		lang = "nb"
	}
	if _, ok := alphabets[lang]; !ok || lang == "" && word != "" {
		return "", fmt.Errorf("no language %q to sort by: give sv (Swedish), da (Danish), nb (Norwegian) or en", word)
	}
	return lang, nil
}

// SortResult reports a sort.
type SortResult struct {
	Range string   `json:"range"`
	Rows  int      `json:"rows"`
	Moved int      `json:"moved"` // rows that changed place
	Notes []string `json:"notes,omitempty"`
}

// sortValue is a cell as Excel orders it: numbers (dates and times
// included), then text, then FALSE and TRUE, then errors; blanks come last
// whichever the direction.
type sortValue struct {
	class int // 0 number, 1 text, 2 logical, 3 error, 4 blank
	num   float64
	key   []byte // text's collation key: case and width do not count
	text  string
}

// sortValues makes cells' sort values.
type sortValues struct {
	coll *collate.Collator
	buf  collate.Buffer
	same *strings.Replacer // letters the language's table does not know for one
	// keys are the texts' met so far: a column often holds few.
	keys map[string][]byte
}

func newSortValues(lang string) *sortValues {
	o := &sortValues{coll: collate.New(alphabets[lang], collate.IgnoreCase, collate.IgnoreWidth), keys: map[string][]byte{}}
	if lang == "da" || lang == "nb" {
		// The tables have aa, Aa and AA as Å, and leave out aA and the wide ones. Case and
		// width do not count, so each A may as well be an a.
		o.same = strings.NewReplacer("A", "a", "Ａ", "a", "ａ", "a")
	}
	return o
}

// of is a cell's; nil is a blank.
func (o *sortValues) of(c *grid.Cell) sortValue {
	if c == nil || c.IsEmpty() {
		return sortValue{class: 4}
	}
	switch c.Kind {
	case grid.Number:
		return sortValue{class: 0, num: c.Num}
	case grid.Text:
		k, ok := o.keys[c.Text]
		if !ok {
			text := c.Text
			if o.same != nil {
				text = o.same.Replace(text)
			}
			k = append([]byte{}, o.coll.KeyFromString(&o.buf, text)...)
			o.buf.Reset()
			o.keys[c.Text] = k
		}
		return sortValue{class: 1, key: k, text: c.Text}
	case grid.Bool:
		v := sortValue{class: 2}
		if c.Bool {
			v.num = 1
		}
		return v
	case grid.Error:
		return sortValue{class: 3}
	}
	return sortValue{class: 4}
}

// sortBy puts units in the order of their keys' values: vals holds them by
// key, then by row. Those that tie stay in the order they were in.
func sortBy(units []sortUnit, keys []SortKey, vals [][]sortValue) {
	type placed struct {
		sortUnit
		at int
	}
	order := func(a, b placed) int {
		for i, k := range keys {
			x, y := &vals[i][a.key], &vals[i][b.key]
			c := compareSort(x, y)
			if c == 0 {
				continue
			}
			if k.Desc && x.class != 4 && y.class != 4 {
				c = -c
			}
			return c
		}
		return a.at - b.at
	}
	list := make([]placed, len(units))
	for i, u := range units {
		list[i] = placed{u, i}
	}
	// Runs of them side by side, then each two runs into one.
	run := max(2048, len(list)/runtime.GOMAXPROCS(0)+1)
	sideBySideIn(len(list), run, func(from, to int) { slices.SortFunc(list[from:to], order) })
	for other := make([]placed, len(list)); run < len(list); run *= 2 {
		sideBySideIn(len(list), 2*run, func(from, to int) {
			a, b := list[from:min(from+run, to)], list[min(from+run, to):to]
			for i := from; i < to; i++ {
				if len(b) == 0 || len(a) > 0 && order(a[0], b[0]) < 0 {
					other[i], a = a[0], a[1:]
				} else {
					other[i], b = b[0], b[1:]
				}
			}
		})
		list, other = other, list
	}
	for i, p := range list {
		units[i] = p.sortUnit
	}
}

// sorting is what a sort asks of the workbook it is in. Each editor gives it
// its own way, and both share the rest: what is refused and in which words, the
// order, and what is said of it.
type sorting struct {
	wb     *grid.Workbook
	s      *grid.Sheet
	r      grid.Range
	keys   []SortKey
	only   []int // rows whose values count; nil for all
	merges []grid.Range
	arrays []grid.Range                                // array formulas entered with Ctrl+Shift+Enter
	spills map[[2]int]grid.Range                       // dynamic arrays: anchor to the range it fills
	tables []tableNow                                  // the sheet's
	whatIf func() (grid.Range, bool)                   // a what-if data table with cells in r
	names  func() *resolver                            // what names point at
	all    func() (calcResult, error)                  // the results of the formulas without one stored
	value  func(row, col int) (grid.Cell, bool, error) // that of one of them
	units  func() ([]sortUnit, *lines, error)          // what moves together
}

// sortPlan is a sort worked out.
type sortPlan struct {
	res  SortResult
	perm []int // perm[i]: the row (offset) that lands at offset i
	to   []int // to[i]: where the row at offset i goes
	// outline is given when levels go with the rows.
	outline *lines
}

// plan checks a sort and works out where its rows go.
func (g *sorting) plan() (sortPlan, error) {
	r, keys, sheet := g.r, g.keys, g.s.Name
	p := sortPlan{res: SortResult{Range: grid.FormatRef(sheet, r), Rows: r.Rows()}}
	if err := checkPivot(g.s, nil, r); err != nil {
		return p, err
	}
	if r.Rows() < 2 {
		return p, nil
	}
	for _, k := range keys {
		if k.Col < r.C1 || k.Col > r.C2 {
			return p, fmt.Errorf("column %s is outside %s", grid.ColName(k.Col), r)
		}
	}
	if err := g.check(); err != nil {
		return p, err
	}
	// Excel sorts no cell of an array formula over several cells, whole or
	// in part; one in a single cell moves with its row.
	for _, rg := range g.arrays {
		if rg.Rows()*rg.Cols() > 1 && !rg.Intersect(r).Empty() {
			what := " takes in part of"
			if within([]grid.Range{rg}, r) {
				what = " takes in"
			}
			return p, fmt.Errorf("%s%s the array formula %s (entered with Ctrl+Shift+Enter), and Excel sorts no cell of an array: sort the cells around it",
				grid.FormatRef(sheet, r), what, grid.FormatRef(sheet, rg))
		}
	}

	if rg, ok := g.whatIf(); ok {
		return p, partOfWhatIf(grid.FormatRef(sheet, r)+" takes in cells of", sheet, rg, "sort the cells around it")
	}

	if err := checkTold(g.s, r, g.spills, "sort"); err != nil {
		return p, err
	}
	vals, err := g.values()
	if err != nil {
		return p, err
	}
	units, outline, err := g.units()
	if err != nil {
		return p, err
	}
	sortBy(units, keys, vals)
	if languageSorted(units, keys, vals) {
		p.res.Notes = append(p.res.Notes, "text order depends on language: for Swedish order (Å, Ä, Ö after Z) sort with --language sv; also da, nb, and en for this one")
	}
	p.outline = outline
	p.perm = make([]int, 0, r.Rows())
	for _, u := range units {
		for i := u.from; i <= u.to; i++ {
			p.perm = append(p.perm, i)
		}
	}
	p.to = make([]int, len(p.perm))
	for i, from := range p.perm {
		p.to[from] = i
		if from != i {
			p.res.Moved++
		}
	}
	if p.res.Moved == 0 {
		return p, nil
	}
	if err := g.checkFormulas(p.to); err != nil {
		return p, err
	}
	p.res.Notes = append(p.res.Notes, g.readers()...)
	return p, nil
}

// A different order would reverse at least one adjacent pair. Only ask
// about the key that actually decided it, not a later column or a heading.
func languageSorted(units []sortUnit, keys []SortKey, vals [][]sortValue) bool {
	for i := 1; i < len(units); i++ {
		for k, key := range vals {
			a, b := &key[units[i-1].key], &key[units[i].key]
			if compareSort(a, b) == 0 {
				continue
			}
			if keys[k].Language == "" && a.class == 1 && b.class == 1 && engine.OrderVariesByLanguage(a.text, b.text) {
				return true
			}
			break
		}
	}
	return false
}

// values are what the rows are ordered by: by key, then by row.
func (g *sorting) values() ([][]sortValue, error) {
	const part = 4096
	r, vals := g.r, make([][]sortValue, len(g.keys))
	var unknown []string
	for i, k := range g.keys {
		vals[i] = make([]sortValue, r.Rows())
		asked := make([]bool, r.Rows())
		sideBySideIn(r.Rows(), part, func(from, to int) {
			order := newSortValues(k.Language)
			for n := from; n < to; n++ {
				c := g.s.At(r.R1+n, k.Col)
				if asked[n] = c != nil && (c.Pending || c.Kind == grid.Picture); !asked[n] {
					vals[i][n] = order.of(c)
				}
			}
		})
		if g.only != nil { // what others show does not matter
			was := asked
			asked = make([]bool, len(was))
			for _, row := range g.only {
				asked[row-r.R1] = was[row-r.R1]
			}
		}
		order := newSortValues(k.Language)
		for n, yes := range asked {
			if !yes {
				continue
			}
			// One at a time: working out a result may give others theirs.
			row := r.R1 + n
			c := g.wb.Value(g.s, row, k.Col)
			if c != nil && c.Kind == grid.Picture {
				return nil, fmt.Errorf("cannot sort by the picture in %s; use another key column", grid.CellName(row, k.Col))
			}
			if c != nil && c.Pending && c.Formula == "" { // no value, and no formula to work out
				unknown = append(unknown, grid.CellName(row, k.Col))
				continue
			}
			if c != nil && !c.IsEmpty() && c.Pending {
				got, ok, err := g.value(row, k.Col)
				if err != nil {
					return nil, err
				}
				if !ok {
					unknown = append(unknown, grid.CellName(row, k.Col))
					continue
				}
				c = &got
			}
			vals[i][n] = order.of(c)
		}
	}
	if len(unknown) > 0 {
		cells := unknown
		sort.Strings(unknown)
		return nil, &grid.UnknownCells{Sheet: g.s.Name, Cells: cells, Err: fmt.Errorf("cannot sort: the sheets calculator cannot compute %s, so the order is unknown until Excel computes %s", listOf(unknown, 5), map[bool]string{true: "it", false: "them"}[len(unknown) == 1])}
	}
	return vals, nil
}

// SortRange sorts the rows of r by keys, as Excel sorts: whole rows of r
// move together, with their formats, notes and links; ties keep their
// order. Formulas move as Excel moves them, their relative references
// shifting with the row; a sort that would change what one means (it
// reads another row of the sorted ones by position, or a column outside
// them in its row) is refused with the reason.
func (e *Editor) SortRange(sheet string, r grid.Range, keys []SortKey) (SortResult, error) {
	if err := e.asSaved(); err != nil {
		return SortResult{}, err
	}
	sheet, err := e.sheetName(sheet)
	if err != nil {
		return SortResult{}, err
	}
	r = e.stretch(sheet, r)
	s := e.wb.Sheet(sheet)
	if s == nil {
		return SortResult{Range: grid.FormatRef(sheet, r), Rows: r.Rows()}, nil
	}
	g := &sorting{wb: e.wb, s: s, r: r, keys: keys, arrays: e.arraysOn(sheet), spills: e.spillsOn(sheet), tables: e.tablesOn(sheet),
		whatIf: func() (grid.Range, bool) { return e.whatIfIn(sheet, r) },
		names:  e.resolver, all: e.results,
		value: func(row, col int) (grid.Cell, bool, error) {
			v, _, ok := e.Evaluate(sheet, row, col)
			return v, ok, nil
		},
		units: func() ([]sortUnit, *lines, error) { return e.sortUnits(sheet, r) }}
	if g.merges, err = e.mergesOn(sheet); err != nil {
		return SortResult{Range: grid.FormatRef(sheet, r), Rows: r.Rows()}, err
	}
	p, err := g.plan()
	res, perm, to, outline := p.res, p.perm, p.to, p.outline
	if err != nil || res.Moved == 0 {
		return res, err
	}

	spans, err := e.linkSpans(sheet, r, grid.Range{})
	if err != nil {
		return res, err
	}
	for i, span := range spans {
		first := span.R1 - r.R1
		dr := to[first] - first
		for j := first + 1; j <= span.R2-r.R1; j++ {
			if to[j]-j != dr {
				return res, fmt.Errorf("sorting %s would separate the rows of the hyperlink over %s; edit it in Excel", res.Range, span)
			}
		}
		spans[i] = shifted(span, dr, 0)
	}
	// Move the rows.
	if err := e.unshareSheet(sheet); err != nil {
		return res, err
	}
	done, err := e.sortRows(sheet, r, perm, to)
	if err != nil {
		return res, err
	}
	if !done {
		if err := e.sortCells(sheet, r, perm, to); err != nil {
			return res, err
		}
	}
	if err := e.restoreLinkSpans(sheet, spans); err != nil {
		return res, err
	}
	if outline != nil {
		if err := outline.reorder(r.R1, perm); err != nil {
			return res, err
		}
		res.Notes = append(res.Notes, "each group went whole, in its order, with the row that sums it up, as in Excel")
	}
	// A sort starts with asSaved. Everything it put in an empty cell
	// came with its own look, even another blank. Reapplying the style
	// recorded at its destination would undo that part of the sort.
	e.wasEmpty = Marks{}
	e.recordSort(sheet, r, to)
	// Comment threads follow their rows when saved.
	e.patches.threadMoves = append(e.patches.threadMoves, threadMove{sheet: sheet, move: func(row, col int) (int, int, bool) {
		if r.Contains(row, col) {
			return r.R1 + to[row-r.R1], col, true
		}
		return row, col, true
	}})
	return res, nil
}

// sortCells puts the cells of r in their new order one by one.
func (e *Editor) sortCells(sheet string, r grid.Range, perm, to []int) error {
	what := pasteAll
	what.batch = e.collectLinks(sheet)
	b, err := e.take(sheet, r)
	if err != nil {
		return err
	}
	e.dropArrays(sheet, r) // arrays in one cell go with their rows (see put)
	moved := &heldCells{}
	for k, h := range b.cells.all() {
		moved.put([2]int{to[k[0]], k[1]}, h)
	}
	if err := e.wipe(sheet, r, moved, what); err != nil {
		return err
	}
	quick, err := e.blockPut(sheet, what)
	if err != nil {
		return err
	}
	for k, h := range moved.all() {
		text := ""
		row := r.R1 + k[0]
		if h.formula != "" {
			text = formula.Shift(h.formula, row-(r.R1+perm[k[0]]), 0)
		}
		if done, err := quick.put(row, r.C1+k[1], h, text); err != nil {
			return err
		} else if done {
			continue
		}
		if err := e.put(sheet, row, r.C1+k[1], h, text, what); err != nil {
			return err
		}
		e.carry(keyOf(sheet, row, r.C1+k[1]), h, text)
	}
	return what.batch.apply(e)
}

// mergesOn lists a sheet's merged cells as they are now.
func (e *Editor) mergesOn(sheet string) ([]grid.Range, error) {
	ms, err := e.f.GetMergeCells(sheet)
	if err != nil {
		return nil, err
	}
	var out []grid.Range
	for _, m := range ms {
		if mr, err := grid.ParseRange(m.GetStartAxis() + ":" + m.GetEndAxis()); err == nil {
			out = append(out, mr)
		}
	}
	return out, nil
}

// sortUnit is rows (offsets) that a sort keeps together, and the one whose
// values place them.
type sortUnit struct{ from, to, key int }

// rowUnits are n rows each for itself.
func rowUnits(n int) []sortUnit {
	out := make([]sortUnit, n)
	for i := range out {
		out[i] = sortUnit{i, i, i}
	}
	return out
}

// sortUnits gives what a sort of the rows of r moves (see groupUnits). The outline
// is given when levels go with the rows.
func (e *Editor) sortUnits(sheet string, r grid.Range) ([]sortUnit, *lines, error) {
	l, err := e.linesOf(sheet, false)
	if err != nil {
		return nil, nil, err
	}
	was := l.states(r.R1, r.R2)
	if len(was) == 0 {
		return rowUnits(r.Rows()), nil, nil
	}
	before, err := e.summaryBefore(sheet, false)
	if err != nil {
		return nil, nil, err
	}
	out, whole, err := groupUnits(sheet, r, func(i int) int { return was[i].level }, before)
	if !whole {
		l = nil
	}
	return out, l, err
}

// groupUnits gives what a sort of the rows of r keeps together, level being those of
// its rows. Rows in a group stay with the row that sums the group up, and go where
// that one goes: whole tells that there is such a group. One whose summary lies
// outside r is sorted row by row, the levels staying where they are (both as Excel
// does: group-sort*). before tells that a summary stands above its group.
func groupUnits(sheet string, r grid.Range, level func(i int) int, before bool) (units []sortUnit, whole bool, err error) {
	n := r.Rows()
	base, deep := maxLevel, 0
	for i := range n {
		base, deep = min(base, level(i)), max(deep, level(i))
	}
	if deep <= base {
		return rowUnits(n), false, nil
	}
	var out []sortUnit
	cut, more := false, false
	for i := 0; i < n; i++ {
		u := sortUnit{i, i, i}
		if before {
			if level(i) > base {
				cut = true // the row over the range sums it up
			} else {
				for u.to+1 < n && level(u.to+1) > base {
					u.to++
				}
			}
		} else {
			for u.to < n && level(u.to) > base {
				u.to++
			}
			if u.key = u.to; u.to == n {
				cut = true
				break
			}
		}
		more = more || u.to > u.from
		out = append(out, u)
		i = u.to
	}
	switch {
	case cut && more:
		return nil, false, fmt.Errorf("%s cuts a group of rows apart from the row that sums it up; sort all of the group with that row, or ungroup it (sheets rows ungroup)", grid.FormatRef(sheet, r))
	case cut:
		return rowUnits(n), false, nil
	}
	return out, true, nil
}

// reorder puts the levels of rows, from row at down, in a new order.
func (l *lines) reorder(at int, perm []int) error {
	was := l.states(at, at+len(perm)-1)
	for i, p := range perm {
		if err := l.set(at+i, was[p]); err != nil {
			return err
		}
	}
	return nil
}

func compareSort(x, y *sortValue) int {
	switch {
	case x.class != y.class:
		return x.class - y.class
	case x.class == 1:
		return bytes.Compare(x.key, y.key)
	case x.num < y.num:
		return -1
	case x.num > y.num:
		return 1
	}
	return 0
}

// check refuses ranges Excel would not sort, or that sorting would
// break: merged cells, hidden rows, dynamic arrays over several cells (and
// their results), and part of an Excel table.
func (g *sorting) check() error {
	s, r, sheet := g.s, g.r, g.s.Name
	for _, mr := range g.merges {
		if !mr.Intersect(r).Empty() {
			return fmt.Errorf("%s holds the merged cells %s, which Excel cannot sort either; unmerge them first (sheets style <file> %s unmerge)", grid.FormatRef(sheet, r), mr, cliRange(sheet, mr))
		}
	}
	var hidden []string
	for row := r.R1; row <= r.R2; row++ {
		if s.RowHidden(row) {
			hidden = append(hidden, fmt.Sprint(row))
		}
	}
	if len(hidden) > 0 {
		if row, _ := strconv.Atoi(hidden[0]); s.Outline.LevelOf(false, row) > 0 {
			if g, ok := s.Folded().Away(row, r.C1); ok {
				return fmt.Errorf("%s holds rows folded away in the group %s; open it first (sheets rows unfold <file> %s), since a sort would move them among the others", grid.FormatRef(sheet, r), g.Lines(), shellWord(sheet+"!"+g.Lines()))
			}
		}
		first, _ := strconv.Atoi(hidden[0])
		for _, on := range filter.InUse(g.wb, s) {
			if rows := on.Rows(); first >= rows.R1 && first <= rows.R2 {
				return &CannotDo{fmt.Sprintf("the filter over %s hides row%s %s: Excel would sort the rows shown and leave those among them; show every row first", grid.FormatRef(sheet, on.Ref), map[bool]string{true: "", false: "s"}[len(hidden) == 1], listOf(hidden, 5)), fmt.Sprintf("sheets filter <file> %s --clear", on.Target())}
			}
		}
		return fmt.Errorf("row%s %s %s hidden (by a filter, or by hand); show %s first (sheets view <file> %s --show %s:%s), since a sort would move %s among the others",
			map[bool]string{true: "", false: "s"}[len(hidden) == 1], listOf(hidden, 5), map[bool]string{true: "is", false: "are"}[len(hidden) == 1],
			map[bool]string{true: "it", false: "them"}[len(hidden) == 1], shellWord(sheet), hidden[0], hidden[len(hidden)-1], map[bool]string{true: "it", false: "them"}[len(hidden) == 1])
	}
	// A dynamic array in one cell (Excel 365 stores many formulas that use
	// arrays so) sorts as a plain formula does, with its row; Excel
	// sorts no dynamic array over several cells, nor its result. The
	// first one in the sheet's order is named, so the message is the same
	// from one run to the next.
	var spilled [][2]int
	fills := maps.Clone(g.spills)
	// A dynamic array the file stores with no result yet (XlsxWriter's
	// write_formula, with the range of its own cell) spills over cells the
	// file does not say: work out how far, as Excel does on open.
	var pending [][2]int
	for a, sp := range fills {
		if sp.Rows()*sp.Cols() == 1 {
			if c := s.At(a[0], a[1]); c != nil && g.wb.AsRead(s, a[0], a[1], c).Pending {
				pending = append(pending, a)
			}
		}
	}
	if len(pending) > 0 {
		// In the sheet's order, so the one named is the same on every run.
		slices.SortFunc(pending, func(x, y [2]int) int { return cmp.Or(cmp.Compare(x[0], y[0]), cmp.Compare(x[1], y[1])) })
		res, err := g.all()
		if err != nil {
			return err
		}
		for _, a := range pending {
			sp, ok := res.arrays[keyOf(sheet, a[0], a[1])]
			if !ok || sp.arr == nil {
				// A spill runs down and to the right from its cell, so
				// one that sheets cannot work out may reach the range from
				// any cell above it or to its left, not only from inside.
				if a[0] <= r.R2 && a[1] <= r.C2 {
					return fmt.Errorf("%s may be reached by the dynamic array formula in %s, whose result sheets cannot work out, so it is unknown whether it spills over several cells (which Excel does not sort); sort its source instead, or wrap it in SORT()",
						grid.FormatRef(sheet, r), grid.CellName(a[0], a[1]))
				}
				continue
			}
			fills[a] = grid.Range{R1: a[0], C1: a[1], R2: a[0] + sp.arr.Rows - 1, C2: a[1] + sp.arr.Cols - 1}
		}
	}
	for a, sp := range fills {
		if sp.Rows()*sp.Cols() > 1 && !sp.Intersect(r).Empty() {
			spilled = append(spilled, a)
		}
	}
	if len(spilled) > 0 {
		a := slices.MinFunc(spilled, func(x, y [2]int) int { return cmp.Or(cmp.Compare(x[0], y[0]), cmp.Compare(x[1], y[1])) })
		sp := fills[a]
		return fmt.Errorf("%s holds the dynamic array formula in %s or its result (%s), which cannot be sorted; sort its source instead, or wrap it in SORT()", grid.FormatRef(sheet, r), grid.CellName(a[0], a[1]), sp)
	}
	for _, t := range g.tables {
		if t.ref.Intersect(r).Empty() {
			continue
		}
		data := grid.Range{R1: t.ref.R1 + t.headers, C1: t.ref.C1, R2: t.ref.R2 - t.totals, C2: t.ref.C2}
		if !within([]grid.Range{r}, data) {
			return fmt.Errorf("%s reaches beyond the data rows of Excel table %s (%s); sort the table's data rows", grid.FormatRef(sheet, r), t, data)
		}
		if r.C1 != data.C1 || r.C2 != data.C2 {
			return fmt.Errorf("%s is part of the columns of Excel table %s; sort all of them (%s), so rows stay whole", grid.FormatRef(sheet, r), t, data)
		}
	}
	return nil
}

// checkFormulas refuses a sort that would change what a formula in the
// sorted rows means. Excel shifts a moved formula's relative references by
// the rows it moved, so the sort is safe when each formula reads cells of
// its own row within the sorted columns, cells outside the sorted rows by
// absolute reference, or whole ranges of them, and when formulas reading
// other rows (a running total, a change from the row above) fill a column
// alike, so the column means the same in the new order.
func (g *sorting) checkFormulas(to []int) error {
	s, r := g.s, g.r
	pattern := map[int]bool{} // columns filled alike with formulas
	alike := make([]bool, r.Cols())
	inTurn(len(alike), func(i int) {
		col, key := r.C1+i, ""
		for row := r.R1; row <= r.R2; row++ {
			c := s.At(row, col)
			if c == nil || c.Formula == "" {
				return
			}
			k, _ := formula.Pattern(c.Formula, row, col)
			if key == "" {
				key = k
			}
			if k != key {
				return
			}
		}
		alike[i] = true
	})
	for i, is := range alike {
		pattern[r.C1+i] = is
	}
	// Rows some at a time, side by side: what is wrong first is said.
	const each = 256
	last := min(r.R2, max(r.R1, s.Used().R2))
	wrong := make([]error, (last-r.R1)/each+1)
	rs := g.names()
	inTurn(len(wrong), func(i int) {
		part := grid.Range{R1: r.R1 + i*each, C1: r.C1, C2: r.C2}
		part.R2 = min(last, part.R1+each-1)
		wrong[i] = g.checkRows(part, to, pattern, rs)
	})
	return cmp.Or(wrong...)
}

// checkRows is checkFormulas for some of the rows.
func (g *sorting) checkRows(part grid.Range, to []int, pattern map[int]bool, rs *resolver) error {
	s, r, sheet := g.s, g.r, g.s.Name
	var bad error
	s.Each(part, func(row, col int, c *grid.Cell) {
		if bad != nil || c.Formula == "" {
			return
		}
		moves := to[row-r.R1] != row-r.R1
		at := grid.FormatRef(sheet, grid.Range{R1: row, C1: col, R2: row, C2: col})
		why := func(problem, fix string) {
			bad = fmt.Errorf("sorting %s would change what %s means: =%s %s. %s", r, at, formula.ShowAt(c.Formula), problem, fix)
		}
		for _, u := range formula.RefUses(c.Formula) {
			if u.Sheet != "" && !strings.EqualFold(u.Sheet, sheet) {
				if !u.AbsRows && u.Range.Rows() < grid.MaxRows {
					why("reads "+u.Text+" by its row, so after the sort it would pair this row with another row there",
						"Look the value up instead (XLOOKUP on a key column), or make the reference absolute")
					return
				}
				continue
			}
			rg := u.Range
			switch {
			case rg.R1 == 1 && rg.R2 == grid.MaxRows: // whole columns
			case u.AbsRows:
				if rg.R2 < r.R1 || rg.R1 > r.R2 || rg.R1 <= r.R1 && rg.R2 >= r.R2 {
					continue
				}
				why("points at "+u.Text+", some of the sorted rows, which will hold other rows' values",
					"Point it at all of the sorted rows, or at cells outside them")
				return
			case u.RelRows && rg.R1 == row && rg.R2 == row:
				if moves && (rg.C1 < r.C1 || rg.C2 > r.C2) {
					why("reads "+u.Text+" in its own row, outside the sorted columns, which stay put",
						"Sort a range that takes in that column too, so rows stay whole")
					return
				}
			case pattern[col]:
				// A column of alike formulas reading other rows: Excel's
				// shifted formulas fill it the same way in the new order.
				if rg.C1 < r.C1 || rg.C2 > r.C2 {
					why("reads "+u.Text+", outside the sorted columns, which stay put",
						"Sort a range that takes in that column too, so rows stay whole")
					return
				}
			default:
				why("reads "+u.Text+", another row, by its position, so after the sort it would read whatever row lands there",
					"Make the reference absolute ($), or clear the formula and add it again after sorting")
				return
			}
		}
		// Names pointing into the sorted rows.
		for _, n := range formula.DepsOf(c.Formula).Names {
			for _, d := range rs.names[strings.ToLower(n)] {
				for _, ref := range formula.Refs(d.text) {
					if ref.Sheet != "" && !strings.EqualFold(ref.Sheet, sheet) {
						continue
					}
					rg := ref.Range
					if rg.R2 < r.R1 || rg.R1 > r.R2 || rg.R1 <= r.R1 && rg.R2 >= r.R2 {
						continue
					}
					why("uses the name "+n+", which points at some of the sorted rows",
						"Point the name at all of the sorted rows, or at cells outside them")
					return
				}
			}
		}
	})
	return bad
}

// readers lists the formulas elsewhere that read single cells or part
// of the sorted rows: after the sort, they read whatever row is there.
func (g *sorting) readers() []string {
	s, r := g.s, g.r
	var hits []string
	for _, sh := range g.wb.Sheets {
		sh.Each(sh.Used(), func(row, col int, c *grid.Cell) {
			if c.Formula == "" || strings.EqualFold(sh.Name, s.Name) && r.Contains(row, col) {
				return
			}
			for _, u := range formula.RefUses(c.Formula) {
				sheet := u.Sheet
				if sheet == "" {
					sheet = sh.Name
				}
				rg := u.Range
				if !strings.EqualFold(sheet, s.Name) || rg.Intersect(r).Empty() || rg.R1 <= r.R1 && rg.R2 >= r.R2 {
					continue
				}
				hits = append(hits, fmt.Sprintf("%s (=%s)", grid.FormatRef(sh.Name, grid.Range{R1: row, C1: col, R2: row, C2: col}), formula.ShowAt(c.Formula)))
				return
			}
		})
	}
	if len(hits) == 0 {
		return nil
	}
	return []string{fmt.Sprintf("%s %s single cells of the sorted rows and now %s whatever row is there: %s",
		countOf(len(hits), "formula"), map[bool]string{true: "reads", false: "read"}[len(hits) == 1], map[bool]string{true: "reads", false: "read"}[len(hits) == 1], listOf(hits, 5))}
}

// listOf joins up to n items, saying how many more there are.
func listOf(items []string, n int) string {
	if len(items) <= n {
		return strings.Join(items, ", ")
	}
	return strings.Join(items[:n], ", ") + fmt.Sprintf(" and %d more", len(items)-n)
}

// shellWord quotes a word for a suggested command when it needs it.
func shellWord(s string) string { return words.Quote(s) }
