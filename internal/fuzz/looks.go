package fuzz

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"maps"
	"path"
	"sort"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// The looks invariant: how each cell is styled after an edit, worked out here
// from the file before it, with this file's own reader of the styles and its
// own implementation of Excel's rules (none of sheets': internal/xlsx/looks.go
// is what it judges).
//
//   - A row (column) inserted takes the look of the line before it, and its
//     height (width); of the borders, each side only where the line after the
//     insert has the same one.
//   - A column added to an Excel table takes the look of the cells left of it, in
//     the table or not, by the same rule; its cell in a totals row takes none.
//   - A row a table takes in takes the look of its last row, as a row inserted
//     would.
//   - A cell typed below others, empty and with no look, takes theirs without
//     the borders (but the left and right ones five rows share), when the last
//     three rows of its column agree or four of the last five do (a header is
//     not counted); see inherited.
//   - A value typed keeps its cell's number format when someone chose that, or
//     it is of its kind, and gives its own (a date's, 1,200's) when not: see
//     typedLook.
//   - Every other cell keeps its look where the edit puts it.
//
//   - A row write --append adds below a plain range is of it: see inherited.
//
// Where the model cannot say (what a sort leaves where, a cell a script types
// after it moved lines), the cell is not judged here; the editors invariant
// holds the two editors' styles against each other for every edit.

// look is how a cell is styled, by what it shows (not by its index).
type look struct {
	num, font, fill, align string
	border                 [4]string // left, right, top, bottom
}

func (l look) String() string {
	var out []string
	add := func(k, v string) {
		if v != "" {
			out = append(out, k+" "+v)
		}
	}
	add("format", l.num)
	add("font", l.font)
	add("fill", l.fill)
	add("align", l.align)
	for i, side := range []string{"left", "right", "top", "bottom"} {
		add(side, l.border[i])
	}
	if len(out) == 0 {
		return "plain"
	}
	return strings.Join(out, ", ")
}

// lookOf is a look as the model expects it: unsure when it cannot say, family
// when the number format is known by its kind alone (a typed value's).
type lookOf struct {
	look
	unsure bool
	family string
	// baked: a table's style may have given it a font, a fill and borders where
	// it has none of its own.
	baked bool
}

func (w lookOf) allows(l look) bool {
	if w.unsure {
		return true
	}
	if w.baked {
		if w.fill == "" {
			l.fill = ""
		}
		for i, own := range w.border {
			if own == "" {
				l.border[i] = ""
			}
		}
		l.font = w.font
	}
	if w.family != "" {
		if family(l.num) != w.family {
			return false
		}
		l.num = w.num
	}
	return w.look == l
}

// sheetLook is the styles of a sheet: its cells', and those of rows and
// columns, which a cell that is not there shows (a row's first), with heights
// and widths set by hand.
type sheetLook struct {
	cells   map[[2]int]lookOf
	rows    map[int]lookOf
	cols    map[int]lookOf
	heights map[int]string
	widths  map[int]string
	r2, c2  int
	outline [2]outline // of the rows, and of the columns (outline.go)
}

func newSheetLook() *sheetLook {
	return &sheetLook{cells: map[[2]int]lookOf{}, rows: map[int]lookOf{}, cols: map[int]lookOf{}, heights: map[int]string{}, widths: map[int]string{}, outline: [2]outline{{lines: map[int]lineAt{}}, {lines: map[int]lineAt{}}}}
}

func (s *sheetLook) at(r, c int) lookOf {
	if l, ok := s.cells[[2]int{r, c}]; ok {
		return l
	}
	if l, ok := s.rows[r]; ok {
		return l
	}
	return s.cols[c]
}

func (s *sheetLook) put(r, c int, l lookOf) {
	s.cells[[2]int{r, c}] = l
	s.r2, s.c2 = max(s.r2, r), max(s.c2, c)
}

// looks is the model of the styles through an edit.
type looks struct {
	sheets map[string]*sheetLook
	// took is the look each cell typed so far took from those above it.
	took map[string]map[[2]int]lookOf
	// own are those of them that had a look before.
	own map[string]map[[2]int]bool
	// made are the rows inserted since the edit (or the line of the batch)
	// began: a cell typed in one keeps the look it was made with. moved are the
	// sheets whose rows or columns came or went in it.
	made  map[string]map[int]bool
	moved map[string]bool
	// below are the rows write --append adds below a table whose data is of.
	below map[string]grid.Range
	// values are the values typed, in order, by where they stand.
	values map[string]map[[2]int][]input.Value
}

func (l *looks) sheet(k string) *sheetLook {
	if l.sheets[k] == nil {
		l.sheets[k] = newSheetLook()
	}
	return l.sheets[k]
}

// next starts a line of a batch: it opens the workbook the line before it
// saved, so what that one typed is the file's now. A script's statements are
// of one session: there, a cell typed after lines moved is judged only in a
// row the script inserted, or below a cell with no look.
func (l *looks) next() {
	if l != nil {
		l.took, l.own, l.values = map[string]map[[2]int]lookOf{}, map[string]map[[2]int]bool{}, map[string]map[[2]int][]input.Value{}
		l.made, l.moved = map[string]map[int]bool{}, map[string]bool{}
		l.below = map[string]grid.Range{}
	}
}

// between is the look a new line's cell takes from the one before it, with the
// borders those after have too.
func between(before lookOf, after ...lookOf) lookOf {
	for _, a := range after {
		for i := range before.border {
			if before.border[i] != a.border[i] {
				before.border[i] = ""
			}
		}
		before.unsure = before.unsure || a.unsure
	}
	return before
}

func moved[V any](m map[[2]int]V, move func(p [2]int) ([2]int, bool)) map[[2]int]V {
	out := map[[2]int]V{}
	for p, v := range m {
		if q, ok := move(p); ok {
			out[q] = v
		}
	}
	return out
}

func shiftKeys[V any](m map[int]V, at, end, n int) map[int]V {
	out := map[int]V{}
	for p, v := range m {
		if q, ok := shiftLine(p, at, end, n); ok {
			out[q] = v
		}
	}
	return out
}

func (l *looks) shift(k string, cols bool, at, end, n int) *sheetLook {
	s := l.sheet(k)
	i := btoi(cols)
	move := func(p [2]int) ([2]int, bool) {
		q, ok := shiftLine(p[i], at, end, n)
		p[i] = q
		return p, ok
	}
	s.cells, l.took[k], l.values[k] = moved(s.cells, move), moved(l.took[k], move), moved(l.values[k], move)
	l.own[k], l.moved[k] = moved(l.own[k], move), true
	if !cols {
		l.made[k] = shiftKeys(l.made[k], at, end, n)
	}
	if cols {
		s.cols, s.widths = shiftKeys(s.cols, at, end, n), shiftKeys(s.widths, at, end, n)
		s.c2 += n
	} else {
		s.rows, s.heights = shiftKeys(s.rows, at, end, n), shiftKeys(s.heights, at, end, n)
		s.r2 += n
	}
	return s
}

func (l *looks) insert(k string, cols bool, at, n int) {
	if l == nil {
		return
	}
	s := l.shift(k, cols, at, 0, n)
	s.outline[btoi(cols)].insert(at, n)
	if at == 1 {
		return // nothing before it: no look
	}
	lines, sizes, far := s.rows, s.heights, s.c2
	cell := func(line, c int) (int, int) { return line, c }
	if !cols {
		l.make(k, at, n)
	}
	if cols {
		lines, sizes, far = s.cols, s.widths, s.r2
		cell = func(line, r int) (int, int) { return r, line }
	}
	was, styled := lines[at-1]
	for i := at; i < at+n; i++ {
		if styled {
			lines[i] = between(was, lines[at+n])
		}
		if h, ok := sizes[at-1]; ok {
			sizes[i] = h
		}
		for c := 1; c <= far; c++ {
			r0, c0 := cell(at-1, c)
			r1, c1 := cell(at+n, c)
			r, c := cell(i, c)
			s.put(r, c, between(s.at(r0, c0), s.at(r1, c1)))
		}
	}
}

// make says rows were made by the edit, with the look they have.
func (l *looks) make(k string, at, n int) {
	if l == nil {
		return
	}
	if l.made[k] == nil {
		l.made[k] = map[int]bool{}
	}
	for r := at; r < at+n; r++ {
		l.made[k][r] = true
	}
}

func (l *looks) delete(k string, cols bool, from, to int) {
	if l != nil {
		pass := l.sheet(k).outline[btoi(cols)].passes(from, to)
		s := l.shift(k, cols, from, to, 0)
		s.outline[btoi(cols)].delete(from, to, pass)
	}
}

// block is a table's column at added (n is 1) or removed: rg is the table's
// range before.
func (l *looks) block(k string, rg grid.Range, totals, at, n int) {
	if l == nil {
		return
	}
	l.moved[k] = true
	s := l.sheet(k)
	move := func(p [2]int) ([2]int, bool) {
		if p[0] < rg.R1 || p[0] > rg.R2 {
			return p, true
		}
		q, ok := shiftLine(p[1], at, at, n)
		return [2]int{p[0], q}, ok
	}
	l.took[k], l.values[k] = moved(l.took[k], move), moved(l.values[k], move)
	l.own[k] = moved(l.own[k], move)
	for r := rg.R1; r <= rg.R2; r++ {
		var row []lookOf
		for c := at; c <= s.c2+1; c++ {
			row = append(row, s.at(r, c))
		}
		if n == 0 {
			for i := range row[1:] {
				s.put(r, at+i, row[i+1])
			}
			continue
		}
		for i, v := range row {
			s.put(r, at+1+i, v)
		}
		like := lookOf{} // nothing left of it
		if at > 1 {
			like = s.at(r, at-1)
		}
		if like = between(like, s.at(r, at+1)); r > rg.R2-totals {
			like = lookOf{}
		}
		if r == rg.R1 && like == (lookOf{}) && r > 1 {
			like.unsure = true // its name is typed there, below what may stand above the table
		}
		s.put(r, at, like)
	}
}

// grow is n rows typed below a table that it takes in.
//
// held says whether a cell held something before the edit: one of those the
// edit emptied keeps its look.
func (l *looks) grow(k string, rg grid.Range, n int, held func(r, c int) bool) {
	if l == nil {
		return
	}
	s := l.sheet(k)
	var likes []lookOf
	for c := rg.C1; c <= rg.C2; c++ {
		// The row below counts as it was before the edit: a look it took as it
		// was typed is not its own.
		below := s.at(rg.R2+n+1, c)
		if took := l.took[k][[2]int{rg.R2 + n + 1, c}]; took != (lookOf{}) {
			below = lookOf{}
		}
		likes = append(likes, between(s.at(rg.R2, c), below))
	}
	for r := rg.R2 + 1; r <= rg.R2+n; r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			if s.at(rg.R2, c) == (lookOf{}) {
				continue
			}
			if !l.typed(k, [2]int{r, c}) && held(r, c) {
				continue
			}
			s.put(r, c, l.under(k, r, c, likes[c-rg.C1]))
		}
	}
	// The cells typed below those rows, and out of the table, have their look
	// from them.
	for c := rg.C1; c <= rg.C2; c++ {
		had, ok := l.took[k][[2]int{rg.R2 + n, c}]
		like := likes[c-rg.C1]
		for r := rg.R2 + n + 1; ok && s.at(rg.R2, c) != (lookOf{}); r++ {
			p := [2]int{r, c}
			if took, typed := l.took[k][p]; !typed || took != had || l.own[k][p] {
				break
			}
			if up, vs := l.values[k][[2]int{r - 1, c}], l.values[k][p]; len(up) > 0 && len(vs) > 0 && up[len(up)-1].Formula == "" && vs[len(vs)-1].Formula != "" {
				like = lookOf{look: look{num: like.num}, unsure: like.unsure, family: like.family} // a total
			}
			l.took[k][p] = like
			s.put(r, c, l.under(k, r, c, like))
		}
	}
}

// under is a look with what was typed in a cell over it.
func (l *looks) under(k string, r, c int, like lookOf) lookOf {
	for _, v := range l.values[k][[2]int{r, c}] {
		like = typedLook(like, v)
	}
	return like
}

// typed tells whether this line of the edit typed a cell that was empty.
func (l *looks) typed(k string, p [2]int) bool {
	_, ok := l.took[k][p]
	return ok
}

// set is a value typed in a cell.
func (l *looks) set(rc *reach, k string, r, c int, v input.Value) {
	if l == nil {
		return
	}
	s := l.sheet(k)
	p := [2]int{r, c}
	cur := s.at(r, c)
	if v.IsEmpty() {
		s.put(r, c, cur)
		return
	}
	if blank, sure := rc.blank(k, p); blank && !l.typed(k, p) {
		took := lookOf{}
		switch {
		case cur != (lookOf{}):
			if l.own[k] == nil {
				l.own[k] = map[[2]int]bool{}
			}
			l.own[k][p] = true
		case l.made[k][r]:
		case l.moved[k] || !sure:
			if r > 1 && s.at(r-1, c) != (lookOf{}) {
				cur.unsure = true
			}
		default:
			took = l.inherited(rc, s, k, r, c, v.Formula != "")
			cur = took
		}
		if l.took[k] == nil {
			l.took[k] = map[[2]int]lookOf{}
		}
		l.took[k][p] = took
	}
	if l.values[k] == nil {
		l.values[k] = map[[2]int][]input.Value{}
	}
	l.values[k][p] = append(l.values[k][p], v)
	s.put(r, c, typedLook(cur, v))
}

// inherited is the look a cell typed below others takes from them, a formula
// or a value (measured in desktop Excel, docs/excel-findings.md): the number
// format, font and fill that the last three rows share, or four of the last
// five with the one right above, and the left and right borders five share; the number format alone when
// only that is shared so, or for a formula below a cell that holds none.
//
// A row write --append adds is of the table, whatever it holds: a formula
// takes what a value does, fewer rows than three give their look when they
// all agree, and the borders the last two share are all kept (one row's, all
// it has).
func (l *looks) inherited(rc *reach, s *sheetLook, k string, r, c int, formula bool) lookOf {
	above := [2]int{r - 1, c}
	added := l.below[k].Contains(r, c)
	if took, ok := l.took[k][above]; ok {
		if vs := l.values[k][above]; formula && len(vs) > 0 && vs[len(vs)-1].Formula == "" { // a total takes the number format alone
			return lookOf{look: look{num: took.num}, unsure: took.unsure, family: took.family}
		}
		return took
	}
	if r == 1 || !added && s.at(r-1, c) == (lookOf{}) {
		return lookOf{}
	}
	if added && r > l.below[k].R1 {
		return lookOf{unsure: true} // below a cell this append left empty
	}
	far := 1
	for p := range rc.was[k] {
		far = max(far, p[1])
	}
	data := func(r int) (any, sure bool) { // a header's row holds text alone
		sure = true
		for c := 1; c <= far; c++ {
			h := rc.held(k, [2]int{r, c})
			if h.data() {
				return true, true
			}
			sure = sure && !h.unsure
		}
		return false, sure
	}
	holdsAny := func(r int) bool {
		for c := 1; c <= far; c++ {
			if !rc.held(k, [2]int{r, c}).empty() {
				return true
			}
		}
		return false
	}
	var rows []int
	last := 0 // how many of them there are down from the topmost row of data
	for u := r - 1; u >= max(1, r-5); u-- {
		p := [2]int{u, c}
		if l.typed(k, p) {
			break
		}
		h := rc.held(k, p)
		if h.empty() && !(added && holdsAny(u)) {
			break
		}
		of, sure := data(u)
		if h.unsure || !sure {
			return lookOf{unsure: true}
		}
		if h.empty() && s.at(u, c) == (lookOf{}) {
			continue // a row appended reads past a blank cell without a look
		}
		rows = append(rows, u)
		if of {
			last = len(rows)
		}
	}
	if last > 0 {
		rows = rows[:last]
	}
	if len(rows) == 0 || s.at(rows[0], c) == (lookOf{}) {
		return lookOf{}
	}
	var looks, whole []look
	for _, u := range rows {
		o := s.at(u, c)
		if o.unsure || o.family != "" {
			return lookOf{unsure: true}
		}
		whole = append(whole, o.look)
		o.border = [4]string{}
		looks = append(looks, o.look)
	}
	need := 3
	if added {
		need = min(need, len(rows))
	}
	shared := func(like func(a, b look) bool) bool {
		run, all := 0, 0
		for i, o := range looks {
			if like(o, looks[0]) {
				all++
				run += btoi(run == i)
			}
		}
		return run >= need || all >= 4
	}
	overFormula := rc.held(k, above).formula != ""
	if vs := l.values[k][above]; len(vs) > 0 { // written over by this edit
		overFormula = vs[len(vs)-1].Formula != ""
	}
	value := !formula || added || overFormula
	switch {
	case value && shared(func(a, b look) bool { return a == b }):
		o := looks[0]
		if added {
			o.border = whole[0].border
			for i := range o.border {
				if len(whole) > 1 && whole[1].border[i] != o.border[i] {
					o.border[i] = ""
				}
			}
			return lookOf{look: o}
		}
		five := len(whole) == 5
		for i, w := range whole {
			five = five && looks[i] == looks[0] && w.border[0] == whole[0].border[0] && w.border[1] == whole[0].border[1]
		}
		if five {
			o.border[0], o.border[1] = whole[0].border[0], whole[0].border[1]
		}
		return lookOf{look: o}
	case shared(func(a, b look) bool { return a.num == b.num }):
		return lookOf{look: look{num: looks[0].num}}
	}
	return lookOf{}
}

// typedLook is the look of a cell once v is typed in it: General takes the
// value's own number format; one Excel hands out itself gives way to a value of
// another kind, and never to a plain number; any other stays (asked of desktop
// Excel and Excel for the web, internal/xlsx/testdata/typed_formats.txt).
// Save that a percent over a number or an amount becomes one in sheets, till
// it is known what Excel does when a person types it.
func typedLook(cur lookOf, v input.Value) lookOf {
	f := map[grid.FormatKind]string{grid.Integer: "number", grid.Decimal: "number", grid.Percent: "percent", grid.Date: "date", grid.DateTime: "date",
		grid.Time: "date", grid.Currency: "currency"}[v.Fmt.Kind]
	if f == "" || cur.unsure {
		return cur
	}
	own := cur
	own.num, own.family = "", f
	have := cur.family
	switch {
	case have == "currency" || have == "percent":
		// A value's own, typed before: a format Excel hands out or not, by its
		// decimals and symbol.
		if f != "number" && f != have {
			cur.unsure = true
		} else if f == "currency" {
			cur.unsure = true // of another currency, perhaps
		}
		return cur
	case have != "":
	case cur.num == "":
		return own
	default:
		have = family(cur.num)
		if keeps, ok := handedOut[cur.num]; ok {
			kind := f
			if v.Fmt.Kind == grid.Time {
				kind = "time"
			}
			if f == "number" || kind == keeps && (f != "currency" || v.Fmt.Symbol == "$") {
				return cur
			}
			return own
		}
	}
	if f == "percent" && (have == "number" || have == "currency") {
		return own
	}
	return cur
}

// handedOut are the number formats Excel hands out itself, as readStyles writes
// them, and the kind of value each keeps ("": plain numbers alone).
var handedOut = map[string]string{
	"$#,##0_);($#,##0)": "currency", "$#,##0_);[Red]($#,##0)": "currency", "$#,##0.00_);($#,##0.00)": "currency", "$#,##0.00_);[Red]($#,##0.00)": "currency",
	"0%": "percent", "0.00%": "percent", "0.00E+00": "", "##0.0E+0": "", "# ?/?": "", "# ??/??": "",
	"mm-dd-yy": "date", "d-mmm-yy": "date", "d-mmm": "date", "mmm-yy": "date", "m/d/yy h:mm": "date",
	"h:mm AM/PM": "time", "h:mm:ss AM/PM": "time", "h:mm": "time", "h:mm:ss": "time", "mm:ss": "time", "[h]:mm:ss": "time", "mmss.0": "time", "mm:ss.0": "time",
	accounting[0]: "", accounting[1]: "", accounting[2]: "", accounting[3]: "",
}

// accounting are ids 41 to 44.
var accounting = [4]string{`_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`, `_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)`,
	`_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)`, `_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)`}

// family is the kind of thing a number format shows: "" (General), number,
// currency, percent, date, text.
func family(code string) string {
	low := strings.ToLower(code)
	var b strings.Builder
	quoted, currency := false, false
	for i := 0; i < len(low); i++ {
		switch c := low[i]; {
		case c == '"':
			quoted = !quoted
		case quoted:
		case c == '\\' || c == '_' || c == '*':
			i++
		case c == '[':
			j := strings.IndexByte(low[i:], ']')
			if j < 0 {
				j = len(low) - i - 1
			}
			currency = currency || strings.HasPrefix(low[i:], "[$") && !strings.HasPrefix(low[i:], "[$-")
			i += j
		default:
			b.WriteByte(c)
		}
	}
	bare := b.String()
	switch {
	case low == "" || low == "general":
		return ""
	case currency || strings.ContainsAny(low, "$€£¥"):
		return "currency"
	case strings.Contains(bare, "%"):
		return "percent"
	case strings.ContainsAny(bare, "ydhs"):
		return "date"
	case strings.ContainsAny(bare, "0#?"):
		return "number"
	}
	return "text"
}

// clear is a clear --all: no look.
func (l *looks) clear(k string, rg grid.Range) {
	if l == nil {
		return
	}
	s := l.sheet(k)
	if rg.R2 == grid.MaxRows { // whole columns, whole rows: as far as the sheet goes
		rg.R2 = s.r2
	}
	if rg.C2 == grid.MaxCols {
		rg.C2 = s.c2
	}
	for r := rg.R1; r <= rg.R2; r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			s.put(r, c, lookOf{})
		}
	}
}

// copy is a paste of from on to: with the look, or (values) its number formats
// alone; a move leaves the cells it empties with none.
func (l *looks) copy(src string, from grid.Range, dst string, to grid.Range, move, values bool) {
	if l == nil {
		return
	}
	a, b := l.sheet(src), l.sheet(dst)
	got := map[[2]int]lookOf{}
	for r := from.R1; r <= from.R2; r++ {
		for c := from.C1; c <= from.C2; c++ {
			got[[2]int{r - from.R1, c - from.C1}] = a.at(r, c)
		}
	}
	if move {
		for d := range got {
			a.put(from.R1+d[0], from.C1+d[1], lookOf{})
		}
	}
	for d, v := range got {
		r, c := to.R1+d[0], to.C1+d[1]
		if values {
			v.unsure = true
		}
		b.put(r, c, v)
	}
}

// lose says the model does not follow the looks of a range (a sort moves its
// rows).
func (l *looks) lose(k string, rg grid.Range) {
	if l == nil {
		return
	}
	s := l.sheet(k)
	for r := rg.R1; r <= min(rg.R2, s.r2); r++ {
		for c := rg.C1; c <= min(rg.C2, s.c2); c++ {
			s.put(r, c, lookOf{unsure: true})
		}
	}
}

// unsay is lose, for cells that may be past the last one with a look.
func (l *looks) unsay(k string, rg grid.Range) {
	if l == nil {
		return
	}
	for r := rg.R1; r <= rg.R2; r++ {
		for c := rg.C1; c <= rg.C2; c++ {
			l.sheet(k).put(r, c, lookOf{unsure: true})
		}
	}
}

// loseCell is lose, for the cell that stood at o (a replace may read its value
// anew, with its number format).
func (l *looks) loseCell(rc *reach, k string, o origin) {
	if l == nil {
		return
	}
	for p, q := range rc.at[k] {
		if q == o {
			l.lose(k, grid.Range{R1: p[0], C1: p[1], R2: p[0], C2: p[1]})
		}
	}
}

func (l *looks) rename(from, to string) {
	if l == nil {
		return
	}
	l.sheets[to] = l.sheet(from)
	delete(l.sheets, from) // alone on its line: nothing typed goes with it
}

func (l *looks) copySheet(from, to string) {
	if l == nil {
		return
	}
	s := l.sheet(from)
	cp := newSheetLook()
	for p, v := range s.cells {
		cp.cells[p] = v
	}
	for p, v := range s.rows {
		cp.rows[p] = v
	}
	for p, v := range s.cols {
		cp.cols[p] = v
	}
	for p, v := range s.heights {
		cp.heights[p] = v
	}
	for p, v := range s.widths {
		cp.widths[p] = v
	}
	cp.r2, cp.c2 = s.r2, s.c2
	cp.outline = [2]outline{s.outline[0].clone(), s.outline[1].clone()}
	l.sheets[to] = cp
}

// newLooks is the model of the styles, from those of the file before the edit.
func newLooks(before map[string]*sheetLook) *looks {
	l := &looks{sheets: map[string]*sheetLook{}}
	l.next()
	for k := range before {
		l.sheets[k] = before[k]
		l.copySheet(k, k)
	}
	return l
}

// check compares the styles of the file saved with the model's: the first
// difference, "" when there is none.
func (l *looks) check(got map[string]*sheetLook, names map[string]string) string {
	var ks []string
	for k := range got {
		ks = append(ks, k)
	}
	sort.Strings(ks)
	for _, k := range ks {
		w, g := l.sheets[k], got[k]
		if w == nil {
			w = newSheetLook() // a sheet the edit made
		}
		for r := 1; r <= max(w.r2, g.r2)+1; r++ {
			for c := 1; c <= max(w.c2, g.c2)+1; c++ {
				if want, is := w.at(r, c), g.at(r, c).look; !want.allows(is) {
					note := ""
					if want.family != "" {
						note = " (a number format of a " + want.family + ")"
					}
					return fmt.Sprintf("%s!%s: the edit should leave it looking [%s]%s, and it looks [%s]", names[k], grid.CellName(r, c), want.look, note, is)
				}
			}
		}
		if msg := sizes("row", "height", w.heights, g.heights, strconv.Itoa); msg != "" {
			return names[k] + ": " + msg
		}
		if msg := sizes("column", "width", w.widths, g.widths, grid.ColName); msg != "" {
			return names[k] + ": " + msg
		}
		for i := range w.outline {
			if msg := w.outline[i].differs(g.outline[i], i == 1); msg != "" {
				return names[k] + ": " + msg
			}
		}
	}
	return ""
}

func sizes(line, what string, want, got map[int]string, name func(int) string) string {
	var ps []int
	for p := range want {
		ps = append(ps, p)
	}
	for p := range got {
		ps = append(ps, p)
	}
	sort.Ints(ps)
	for _, p := range ps {
		if want[p] != got[p] {
			return fmt.Sprintf("the edit should leave %s %s with the %s %q, and it has %q (\"\": none set)", line, name(p), what, want[p], got[p])
		}
	}
	return ""
}

// An outline on a whole column can put a cell in the last row.
// When the defaults agree, every cell absent from both files agrees
// by construction. Compare the union in that case, still naming the
// first difference in reading order.
func differentLook(a, b *sheetLook) (row, col int) {
	rows, cols := max(a.r2, b.r2)+1, max(a.c2, b.c2)+1
	if int64(rows)*int64(cols) > 4*int64(len(a.cells)+len(b.cells)+64) && maps.Equal(a.rows, b.rows) && maps.Equal(a.cols, b.cols) {
		for _, s := range []*sheetLook{a, b} {
			for p := range s.cells {
				r, c := p[0], p[1]
				if (row == 0 || r < row || r == row && c < col) && a.at(r, c).look != b.at(r, c).look {
					row, col = r, c
				}
			}
		}
		return row, col
	}
	for r := 1; r <= rows; r++ {
		for c := 1; c <= cols; c++ {
			if a.at(r, c).look != b.at(r, c).look {
				return r, c
			}
		}
	}
	return 0, 0
}

// compareLooks says how the styles two editors saved differ, "" when they are
// the same.
func compareLooks(stream, full map[string]*sheetLook, name func(string) string) string {
	var ks []string
	for k := range stream {
		ks = append(ks, k)
	}
	sort.Strings(ks)
	for _, k := range ks {
		a, b := stream[k], full[k]
		if b == nil {
			continue // the sheets are compared before
		}
		if r, c := differentLook(a, b); r != 0 {
			return fmt.Sprintf("%s!%s: the streaming editor's file styles it [%s], the full editor's [%s]", name(k), grid.CellName(r, c), a.at(r, c).look, b.at(r, c).look)
		}
		if msg := sizes("row", "height", b.heights, a.heights, strconv.Itoa); msg != "" {
			return name(k) + ": in the streaming editor's file, by the full editor's, " + msg
		}
		if msg := sizes("column", "width", b.widths, a.widths, grid.ColName); msg != "" {
			return name(k) + ": in the streaming editor's file, by the full editor's, " + msg
		}
		for i := range a.outline {
			if msg := b.outline[i].differs(a.outline[i], i == 1); msg != "" {
				return name(k) + ": in the streaming editor's file, by the full editor's, " + msg
			}
		}
	}
	return ""
}

// element is a piece of XML as it stands, with the elements in it.
type element struct {
	XMLName xml.Name
	Attrs   []xml.Attr `xml:",any,attr"`
	In      []element  `xml:",any"`
	Text    string     `xml:",chardata"`
}

func (e *element) attr(name string) string {
	if e != nil {
		for _, a := range e.Attrs {
			if a.Name.Local == name && a.Name.Space == "" {
				return a.Value
			}
		}
	}
	return ""
}

func (e *element) child(name string) *element {
	if e != nil {
		for i := range e.In {
			if e.In[i].XMLName.Local == name {
				return &e.In[i]
			}
		}
	}
	return nil
}

func isOn(v string) bool { return v == "1" || v == "true" }

// builtinCodes are the number formats Excel knows by number.
var builtinCodes = map[int]string{0: "", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
	5: "$#,##0_);($#,##0)", 6: "$#,##0_);[Red]($#,##0)", 7: "$#,##0.00_);($#,##0.00)", 8: "$#,##0.00_);[Red]($#,##0.00)",
	41: accounting[0], 42: accounting[1], 43: accounting[2], 44: accounting[3], 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
	14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm",
	37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@"}

// color is a color as an element names it.
func color(e *element) string {
	switch {
	case e == nil || isOn(e.attr("auto")):
		return ""
	case e.attr("rgb") != "":
		s := strings.ToUpper(e.attr("rgb"))
		return s[max(0, len(s)-6):]
	case e.attr("theme") != "":
		return "theme " + e.attr("theme") + strings.TrimSuffix(" "+e.attr("tint"), " ")
	}
	return "indexed " + e.attr("indexed")
}

// readStyles are the looks of a workbook's cell formats, by index.
func readStyles(part *element) []look {
	list := func(name string) []element {
		if l := part.child(name); l != nil {
			return l.In
		}
		return nil
	}
	codes := map[int]string{}
	for _, n := range list("numFmts") {
		id, _ := strconv.Atoi(n.attr("numFmtId"))
		codes[id] = strings.NewReplacer(`\-`, "-", `\ `, " ", `\(`, "(", `\)`, ")", `"$"`, "$", `\$`, "$").Replace(n.attr("formatCode"))
	}
	var fonts, fills []string
	var borders [][4]string
	for _, f := range list("fonts") {
		var out []string
		for _, on := range []string{"b", "i", "strike", "u"} {
			if e := f.child(on); e != nil && e.attr("val") != "0" && e.attr("val") != "false" && e.attr("val") != "none" {
				out = append(out, on)
			}
		}
		out = append(out, f.child("name").attr("val"), f.child("sz").attr("val"))
		if c := color(f.child("color")); c != "" && c != "theme 1" {
			out = append(out, c)
		}
		fonts = append(fonts, strings.Join(out, " "))
	}
	for _, f := range list("fills") {
		p := f.child("patternFill")
		switch t := p.attr("patternType"); {
		case p == nil:
			fills = append(fills, fmt.Sprintf("%v", f.In))
		case t == "" || t == "none":
			fills = append(fills, "")
		case t == "solid":
			fills = append(fills, color(p.child("fgColor")))
		default:
			fills = append(fills, t+" "+color(p.child("fgColor"))+" "+color(p.child("bgColor")))
		}
	}
	for _, b := range list("borders") {
		var sides [4]string
		for i, side := range []string{"left", "right", "top", "bottom"} {
			if e := b.child(side); e.attr("style") != "" && e.attr("style") != "none" {
				sides[i] = strings.TrimSpace(e.attr("style") + " " + color(e.child("color")))
			}
		}
		borders = append(borders, sides)
	}
	var out []look
	for _, x := range list("cellXfs") {
		num := func(name string) int { n, _ := strconv.Atoi(x.attr(name)); return n }
		var l look
		id := num("numFmtId")
		code, ok := codes[id]
		if !ok {
			if code, ok = builtinCodes[id]; !ok {
				code = "format " + strconv.Itoa(id)
			}
		}
		if !strings.EqualFold(code, "General") {
			l.num = code
		}
		if n := num("fontId"); n < len(fonts) {
			l.font = fonts[n]
		}
		if n := num("fillId"); n < len(fills) {
			l.fill = fills[n]
		}
		if n := num("borderId"); n < len(borders) {
			l.border = borders[n]
		}
		if a := x.child("alignment"); a != nil {
			for _, k := range []string{"horizontal", "vertical", "wrapText", "indent", "textRotation", "shrinkToFit"} {
				if v := a.attr(k); v != "" && v != "0" && v != "false" && v != "general" && v != "bottom" {
					l.align = strings.TrimSpace(l.align + " " + k + "=" + v)
				}
			}
		}
		if p := x.child("protection"); p != nil && (p.attr("locked") == "0" || isOn(p.attr("hidden"))) {
			l.align = strings.TrimSpace(l.align + " locked=" + p.attr("locked") + " hidden=" + p.attr("hidden"))
		}
		out = append(out, l)
	}
	// The workbook's own font is no look: cells are told from the first format.
	if len(out) > 0 {
		base := out[0].font
		for i := range out {
			if out[i].font == base {
				out[i].font = ""
			}
		}
	}
	return out
}

// readLooks reads the styles of every sheet of a file, by its name in lower
// case.
func readLooks(data []byte) (map[string]*sheetLook, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	files := map[string]*zip.File{}
	for _, zf := range zr.File {
		files[zf.Name] = zf
	}
	read := func(name string, v any) error {
		zf := files[name]
		if zf == nil {
			return fmt.Errorf("no part %s", name)
		}
		r, err := zf.Open()
		if err != nil {
			return err
		}
		defer r.Close()
		return xml.NewDecoder(r).Decode(v)
	}
	var wb, rels, st element
	if err := read("xl/workbook.xml", &wb); err != nil {
		return nil, err
	}
	if err := read("xl/_rels/workbook.xml.rels", &rels); err != nil {
		return nil, err
	}
	if err := read("xl/styles.xml", &st); err != nil {
		return nil, err
	}
	styles := readStyles(&st)
	parts := map[string]string{}
	for i := range rels.In {
		t := rels.In[i].attr("Target")
		if !strings.HasPrefix(t, "/") {
			t = "/xl/" + t
		}
		parts[rels.In[i].attr("Id")] = strings.TrimPrefix(path.Clean(t), "/")
	}
	out := map[string]*sheetLook{}
	for _, sh := range wb.child("sheets").In {
		id := ""
		for _, a := range sh.Attrs {
			if a.Name.Local == "id" {
				id = a.Value
			}
		}
		zf := files[parts[id]]
		if zf == nil {
			continue
		}
		r, err := zf.Open()
		if err != nil {
			return nil, err
		}
		s, err := readSheetLook(r, styles)
		r.Close()
		if err != nil {
			return nil, err
		}
		out[strings.ToLower(sh.attr("name"))] = s
	}
	return out, nil
}

func readSheetLook(r io.Reader, styles []look) (*sheetLook, error) {
	s := newSheetLook()
	style := func(v string) lookOf {
		n, _ := strconv.Atoi(v)
		if n < 0 || n >= len(styles) {
			return lookOf{look: look{num: "no format " + v}}
		}
		return lookOf{look: styles[n]}
	}
	d := xml.NewDecoder(r)
	row, col := 0, 0
	for {
		tok, err := d.Token()
		if err == io.EOF {
			return s, nil
		}
		if err != nil {
			return nil, err
		}
		switch t := tok.(type) {
		case xml.EndElement:
			if t.Name.Local == "sheetData" {
				return s, nil
			}
		case xml.StartElement:
			switch t.Name.Local {
			case "outlinePr":
				s.outline[0].before, s.outline[1].before = isOff(attr(t, "summaryBelow")), isOff(attr(t, "summaryRight"))
			case "col":
				lo, _ := strconv.Atoi(attr(t, "min"))
				hi, _ := strconv.Atoi(attr(t, "max"))
				l := style(attr(t, "style"))
				if attr(t, "style") == "" {
					l = style("0")
				}
				for c := lo; c <= min(hi, lo+200); c++ {
					s.outline[1].read(c, t)
					if l != (lookOf{}) {
						s.cols[c] = l
					}
					if w, err := strconv.ParseFloat(attr(t, "width"), 64); err == nil && isOn(attr(t, "customWidth")) {
						s.widths[c] = strconv.FormatFloat(w, 'f', 2, 64)
					}
				}
			case "row":
				row++
				if n, err := strconv.Atoi(attr(t, "r")); err == nil {
					row = n
				}
				col = 0
				s.outline[0].read(row, t)
				if isOn(attr(t, "customFormat")) {
					s.rows[row] = style(attr(t, "s"))
				}
				if h, err := strconv.ParseFloat(attr(t, "ht"), 64); err == nil && isOn(attr(t, "customHeight")) {
					s.heights[row] = strconv.FormatFloat(h, 'f', 2, 64)
				}
			case "c":
				col++
				if _, c, ok := grid.ParseCell(attr(t, "r")); ok {
					col = c
				}
				v := attr(t, "s")
				if v == "" {
					v = "0"
				}
				s.put(row, col, style(v))
			}
		}
	}
}
