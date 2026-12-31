package delim

import (
	"slices"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// writer writes a sheet as a delimited file, over the one it was read from where
// there is one.
type writer struct {
	d        Dialect
	sep, nl  string
	inner    string // the line break within a field
	date1904 bool
	value    func(row, col int) (grid.Cell, grid.Format, error)
	cols     int // up to the last with a value
	width    int // how many fields a new row has
	limit    int // when the separator is uncertain, the widest original row
	out      []byte

	directive string // before the records, even when they are all new

	f       *File
	rowFrom []int32
	colFrom []int32
	is      []rowNow
	moved   bool // columns came or went
	requote bool // an empty field left alone in its row needs quotes
	tracked bool // the editor followed the rows; never guess by rounded values
	full    int  // the usual number of fields, where the columns are now
	wider   bool // columns were added beyond any there was
	texts   *texts
	quotes  *quoting
	raws    []string // of the row being written
	fix     fixes
	losses  []loss               // values written that read back as others
	own     map[grid.Format]bool // whether the file has a number of that look
}

func (w *writer) begin(rows int) {
	if line := w.directive; line != "" {
		w.out = append(w.out, line...)
		if rows > 0 && !strings.HasSuffix(line, "\n") && !strings.HasSuffix(line, "\r") {
			w.out = append(w.out, w.nl...)
		}
	}
}

// fresh writes a new file or a sheet that was cleared as a whole.
func (w *writer) fresh(rows int) error {
	w.begin(rows)
	for r := 1; r <= rows; r++ {
		for c := 1; c <= w.width; c++ {
			v, f, err := w.value(r, c)
			if err != nil {
				return err
			}
			if c > 1 {
				w.out = append(w.out, w.sep...)
			}
			w.put(r, c, &v, f, w.d, false)
		}
		if w.fix.fence {
			w.out = append(w.out, w.sep...)
		}
		w.out = append(w.out, w.nl...)
	}
	if !w.d.FinalNewline && rows > 0 {
		w.out = w.out[:len(w.out)-len(w.nl)]
	}
	return nil
}

// field writes one, in quotes or as it is.
func (w *writer) field(t string, quoted bool) {
	if len(w.out) == 0 && !w.d.Tabs {
		// A first value, alone or with an empty second field, can
		// otherwise turn into a separator directive.
		_, skip := input.Separator(t)
		quoted = quoted || skip > 0 || strings.EqualFold(t, "sep=")
	}
	// Another stray mark in a new value could make a one-column file
	// look split. Quote that value, not the rows we left alone.
	protect := w.fix.quote || w.limit == 1
	if !quoted && !mustQuote(t, w.sep) && (!protect || !strings.ContainsAny(t, ",;\t|")) {
		w.out = append(w.out, t...)
		return
	}
	if w.inner != "\n" && strings.Contains(t, "\n") {
		t = strings.ReplaceAll(strings.ReplaceAll(t, "\r\n", "\n"), "\n", w.inner)
	}
	w.out = append(w.out, '"')
	w.out = append(w.out, strings.ReplaceAll(t, `"`, `""`)...)
	w.out = append(w.out, '"')
}

// mustQuote tells whether a field would be read otherwise without quotes; or
// may be, by other programs. The rule is that of encoding/csv.
func mustQuote(t, sep string) bool {
	if t == "" {
		return false
	}
	if t == `\.` || strings.Contains(t, sep) || strings.ContainsAny(t, "\"\r\n") {
		return true
	}
	r, _ := utf8.DecodeRuneInString(t)
	return unicode.IsSpace(r)
}

// rowNow is what a row to write is.
type rowNow struct {
	from int32 // the row of the file it is, from 0, or -1
	same bool  // with all it held
}

// over writes the sheet over the file it came from.
func (w *writer) over(rows int, o *Origin) error {
	f := o.File
	if f.sheet == nil {
		f.Editing("")
	}
	w.own = map[grid.Format]bool{}
	w.f, w.tracked, w.rowFrom, w.colFrom = f, o.Rows != nil, o.Rows, o.Cols
	w.out = make([]byte, 0, len(f.text)+len(f.text)/16)
	for c, k := range w.colFrom {
		w.moved = w.moved || int(k) != c+1
		if k > 0 && int(k) <= f.width {
			w.full = c + 1
		}
	}
	w.moved = w.moved || w.colFrom != nil && len(w.colFrom) < f.most()
	if !w.moved {
		w.full, w.colFrom = f.width, upTo(f.most())
	} else {
		// Columns put in right after the last are the table's too.
		for w.full < len(w.colFrom) && w.colFrom[w.full] == 0 {
			w.full++
		}
	}
	w.wider = w.cols > max(w.full, len(w.colFrom))
	w.width = max(w.cols, w.full)

	if w.rowFrom == nil {
		var err error
		if w.rowFrom, err = w.align(rows); err != nil {
			return err
		}
	}
	if len(w.colFrom) > 0 && rows < len(w.rowFrom) {
		// Clearing the last value of a row isn't deleting that row: its
		// other fields (including quoted empty ones) are still there,
		// even when it was the value's column that went.
		value, last := w.value, rows
		w.value = func(r, c int) (grid.Cell, grid.Format, error) {
			if r > last {
				return grid.Cell{}, grid.Format{}, nil
			}
			return value(r, c)
		}
		rows = len(w.rowFrom)
	}
	is, err := w.recognise(rows)
	if err != nil {
		return err
	}
	return w.rows(is)
}

func (w *writer) rows(is []rowNow) error {
	w.is = is
	w.begin(len(is))
	for r, now := range is {
		last := r == len(is)-1 && w.f.tail == ""
		if err := w.row(r+1, now, last); err != nil {
			return err
		}
	}
	w.lineEnd(w.f.tail)
	return nil
}

// align finds which row of the file each of the sheet is, where nobody followed
// them: the same ones from the top and from the bottom, between them those of the same
// values, and those of other values are the free ones after the row before them.
func (w *writer) align(rows int) ([]int32, error) {
	f := w.f
	n := len(f.rows)
	for n > 0 && f.blank(n-1) {
		n--
	}
	from := make([]int32, rows, rows+len(f.rows)-n)
	keys := make([][]key, 0, rows)
	for r := 1; r <= rows; r++ {
		row := make([]key, w.cols)
		for c := range row {
			v, _, err := w.value(r, c+1)
			if err != nil {
				return nil, err
			}
			row[c] = keyOf(&v)
		}
		keys = append(keys, trimmed(row))
	}
	taken := make([]bool, len(f.rows))
	var buf []key
	is := func(r, i int) bool {
		if buf = f.keysOf(i, buf); !equalKeys(buf, keys[r]) {
			return false
		}
		from[r], taken[i] = int32(i+1), true
		return true
	}
	top := 0
	for top < min(rows, n) && is(top, top) {
		top++
	}
	end := 0
	for end < min(rows, n)-top && is(rows-1-end, n-1-end) {
		end++
	}
	if top+end < min(rows, n) {
		m := newMatcher(f, taken)
		for r := top; r < rows-end; r++ {
			if len(keys[r]) > 0 {
				from[r] = m.take(keys[r]) + 1
			}
		}
		for r := top; r < rows-end; {
			if from[r] > 0 {
				r++
				continue
			}
			first := r
			for r < rows-end && from[r] == 0 {
				r++
			}
			free := 0
			if first > 0 {
				free = int(from[first-1])
			}
			last := free
			for last < n && !taken[last] {
				last++
			}
			w.pair(keys[first:r], from[first:r], free, last)
		}
	}
	for i := n; i < len(f.rows); i++ { // empty rows at the end
		from = append(from, int32(i+1))
	}
	return from, nil
}

// pairAtMost is how many values pair compares, some hundredths of a second's work.
const pairAtMost = 16_000_000

// pair finds which of the file's rows from first up to last, all free, each of some rows
// that follow each other is, and leaves 0 where it is none. They keep their order, and
// as many values as can be stand where they stood: with a row deleted, one that was
// changed is still itself, not the deleted one. Of too many rows, the first is the first.
func (w *writer) pair(keys [][]key, from []int32, first, last int) {
	n, m := len(keys), last-first
	if n == 0 || m == 0 {
		return
	}
	if n == 1 && m == 1 || n > pairAtMost/m/max(w.cols, 8) {
		for r, i := 0, first; r < n && i < last; r++ {
			if (len(keys[r]) == 0) == w.f.blank(i) {
				i++
				from[r] = int32(i)
			}
		}
		return
	}
	was := make([][]key, m)
	for i := range was {
		was[i] = w.f.keysOf(first+i, nil)
	}
	// What a pair is worth: any value alike more than all pairs there can be.
	each := min(n, m) + 1
	worth := func(r, i int) int {
		if (len(keys[r]) == 0) != (len(was[i]) == 0) {
			return -1
		}
		alike := 0
		for c := range min(len(keys[r]), len(was[i])) {
			if keys[r][c] == was[i][c] && keys[r][c] != (key{}) {
				alike++
			}
		}
		return alike*each + 1
	}
	// best[r*(m+1)+i] is the most that the rows from r and the file's from i can come to.
	best := make([]int, (n+1)*(m+1))
	for r := n - 1; r >= 0; r-- {
		for i := m - 1; i >= 0; i-- {
			at := r*(m+1) + i
			best[at] = max(best[at+1], best[at+m+1])
			if x := worth(r, i); x > 0 {
				best[at] = max(best[at], x+best[at+m+2])
			}
		}
	}
	for r, i := 0, 0; r < n && i < m; {
		at := r*(m+1) + i
		switch x := worth(r, i); {
		case x > 0 && best[at] == x+best[at+m+2]:
			from[r] = int32(first + i + 1)
			r, i = r+1, i+1
		case best[at] == best[at+1]:
			i++
		default:
			r++
		}
	}
}

func upTo(n int) []int32 {
	out := make([]int32, n)
	for i := range out {
		out[i] = int32(i + 1)
	}
	return out
}

// blank tells whether a row of the file holds no value.
func (f *File) blank(i int) bool {
	for _, c := range f.sheet.Row(i + 1) {
		if !c.IsEmpty() {
			return false
		}
	}
	return true
}

// colOf is the column of the file, from 0, that a column of the sheet, from 1, is;
// -1 for a new one.
func (w *writer) colOf(c int) int {
	if !w.moved {
		return c - 1
	}
	if c > len(w.colFrom) {
		return -1
	}
	return int(w.colFrom[c-1]) - 1
}

// recognise tells of each row up to rows which of the file's it is: the one it is
// known to be, or else one of the same values that is no other's.
func (w *writer) recognise(rows int) ([]rowNow, error) {
	f := w.f
	is := make([]rowNow, rows)
	taken := make([]bool, len(f.rows))
	var others []int
	var keys []key
	keysAt := func(r int) error {
		keys = keys[:0]
		for c := 1; c <= w.cols; c++ {
			v, _, err := w.value(r, c)
			if err != nil {
				return err
			}
			keys = append(keys, keyOf(&v))
		}
		return nil
	}
	for r := range is {
		is[r].from = -1
		if r < len(w.rowFrom) {
			is[r].from = w.rowFrom[r] - 1
		}
		i := is[r].from
		if i < 0 {
			others = append(others, r)
			continue
		}
		if err := keysAt(r + 1); err != nil {
			return nil, err
		}
		was := f.sheet.Row(int(i) + 1)
		differ, seen := 0, 0
		for c, k := range keys {
			old := key{}
			if at := w.colOf(c + 1); at >= 0 && at < len(was) {
				old = keyOf(&was[at])
				if old != (key{}) {
					seen++
				}
			}
			if old != k {
				differ++
			}
		}
		if !w.moved { // what it held right of the sheet's last value
			for c := len(keys); c < len(was); c++ {
				if keyOf(&was[c]) != (key{}) {
					differ++
				}
			}
		}
		is[r].same = differ == 0
		if differ < 2 {
			taken[i] = true
		} else {
			others = append(others, r)
		}
	}
	if w.moved || w.tracked {
		others = nil // different columns, or we know which rows they are
	}
	// Rows with other values than theirs, and new ones: are they the file's?
	var m *matcher
	want, many := map[key]bool{}, 0
	for _, r := range others {
		if err := keysAt(r + 1); err != nil {
			return nil, err
		}
		if len(trimmed(keys)) > 0 {
			if m == nil {
				m = newMatcher(f, taken)
			}
			if i := m.take(trimmed(keys)); i >= 0 {
				is[r] = rowNow{i, true}
			}
		}
	}
	for r, now := range is {
		if now.same && !w.moved {
			continue
		}
		if many += w.cols; many > fewCells {
			want = nil
			break
		}
		if err := keysAt(r + 1); err != nil {
			return nil, err
		}
		for _, k := range keys {
			want[k] = true
		}
	}
	if many > 0 {
		own := w.d
		own.Plain = false
		w.texts = f.textsFor(want, own, w.date1904)
	}
	return is, nil
}

// styled is how a value of format fm is written, and in which format. Where the others
// are to be plain, it is still as the file writes its own if one of them has that look
// (1.249,00); and a number of no format takes the decimals of the field whose place it
// has (900,00), which a workbook made of the file has as plain numbers. was is the look
// of that field.
func (w *writer) styled(v *grid.Cell, fm, was grid.Format) (Dialect, grid.Format) {
	d := w.d
	if !d.Plain || v.Kind != grid.Number {
		return d, fm
	}
	if fm.Kind == grid.General && (was.Kind == grid.Integer || was.Kind == grid.Decimal) && !groups(was) {
		fm = was
	}
	is, ok := w.own[fm]
	if !ok {
		is = slices.ContainsFunc(w.f.looks, func(l grid.Format) bool { return sameLook(l, fm, v.Kind) })
		w.own[fm] = is
	}
	d.Plain = !is
	return d, fm
}

// lookOf is the format a field of the file was written in, if it is a number's.
func (w *writer) lookOf(row int32, at int) grid.Format {
	if row < 0 || at < 0 {
		return grid.Format{}
	}
	if x := w.f.sheet.At(int(row)+1, at+1); x != nil && x.Kind == grid.Number {
		return w.f.looks[x.Fmt]
	}
	return grid.Format{}
}

// row writes one; last tells that the file ends with it.
func (w *writer) row(r int, now rowNow, last bool) error {
	var body, end string
	w.raws = w.raws[:0]
	if now.from >= 0 {
		w.raws, body, end = w.f.raws(int(now.from), w.raws)
	}
	n := len(w.raws)
	if now.same && !w.moved {
		w.out = append(w.out, body...)
		if w.wider && n >= w.full && n > 0 {
			for range w.width - n {
				w.out = append(w.out, w.sep...)
			}
		}
	} else if err := w.fields(r, now, n); err != nil {
		return err
	}
	if w.fix.fence && (n > 0 || w.cols > 0) {
		w.out = append(w.out, w.sep...)
	}
	switch { // the last line of a file may end without a break
	case last && !w.d.FinalNewline:
		return nil
	case end == "":
		end = w.nl
	}
	w.lineEnd(end)
	return nil
}

// lineEnd writes a line break. A line feed right after a carriage return that ended the line
// before would be one with it, and a blank line less.
func (w *writer) lineEnd(end string) {
	if strings.HasPrefix(end, "\n") && len(w.out) > 0 && w.out[len(w.out)-1] == '\r' {
		end = "\r" + strings.Repeat("\r", strings.Count(end, "\n")-1)
	}
	w.out = append(w.out, end...)
}

// fields writes a row field by field: those of the file it still has as they
// were.
func (w *writer) fields(r int, now rowNow, n int) error {
	f := w.f
	start := len(w.out)
	width := w.width
	var was []grid.Cell
	if now.from >= 0 {
		was = f.sheet.Row(int(now.from) + 1)
	}
	if n > 0 { // as many fields as it had
		width = n
		if w.moved {
			width = 0
			for c := range w.colFrom {
				if k := w.colFrom[c]; k > 0 && int(k) <= n {
					width = c + 1
				}
			}
		}
		if n >= f.width {
			width = max(width, w.full)
			if w.wider {
				width = w.width
			}
		}
	} else if now.from >= 0 && w.moved && len(was) == 0 {
		width = 0 // a blank line
	}
	for c := 1; c <= max(width, w.cols); c++ {
		v, fm := grid.Cell{}, grid.Format{}
		if c <= w.cols {
			var err error
			if v, fm, err = w.value(r, c); err != nil {
				return err
			}
		}
		k := keyOf(&v)
		if c > width {
			if k == (key{}) {
				continue
			}
			for ; width < c; width++ { // those between
				if width > 0 {
					w.out = append(w.out, w.sep...)
				}
			}
		} else if c > 1 {
			w.out = append(w.out, w.sep...)
		}
		at := w.colOf(c)
		raw, old := "", key{}
		if at >= 0 && at < n {
			raw = w.raws[at]
			if at < len(was) {
				old = keyOf(&was[at])
			}
			if old == k {
				// The editor's format is not the spelling: a time may
				// hold fractions its format never shows. No retry may
				// reformat or even re-quote this field.
				w.out = append(w.out, raw...)
				continue
			}
		}
		// A value the file held keeps the text it had, when that text shows
		// the value as the cell now does.
		t, ok := "", false
		if k != (key{}) && w.texts != nil {
			t, ok = w.texts.keep(max(at, 0), &v, fm)
		}
		quoted := w.likes(int(now.from), at, k.kind, old.kind, raw)
		if ok || k == (key{}) {
			w.field(w.zeroed(r, c, t), quoted)
			continue
		}
		d, fm := w.styled(&v, fm, w.lookOf(now.from, at))
		w.put(r, c, &v, fm, d, quoted)
	}
	if n > 0 && width == 1 && len(w.out) == start {
		// A single empty field without quotes would become a blank
		// line, not a field, and at the end not even a row.
		w.out = append(w.out, '"', '"')
		if at := w.colOf(1); at >= 0 && at < n && w.raws[at] == "" {
			w.requote = true
		}
	}
	return nil
}

// quoting is which fields of a file stand in quotes that need none: how many do,
// and how many do not.
type quoting struct {
	head, body map[quoteKind][2]int
}

// quoteKind is a kind of value in a column; -1 for all of them, and all columns.
type quoteKind struct{ col, kind int }

// rowsLookedAt is how many rows tell how a file quotes.
const rowsLookedAt = 5000

func (w *writer) quoted() *quoting {
	if w.quotes != nil {
		return w.quotes
	}
	q := &quoting{map[quoteKind][2]int{}, map[quoteKind][2]int{}}
	w.quotes = q
	if !strings.Contains(w.f.text, `"`) {
		return q
	}
	crlf, lf := false, false
	var raws []string
	for i := range min(len(w.f.rows), rowsLookedAt) {
		raws, _, _ = w.f.raws(i, raws[:0])
		cells := w.f.sheet.Row(i + 1)
		at := q.body
		if i == 0 {
			at = q.head
		}
		for c, raw := range raws {
			kind := grid.Empty
			if c < len(cells) {
				kind = cells[c].Kind
			}
			in := 1
			if strings.HasPrefix(raw, `"`) {
				in = 0
				if strings.Contains(raw, "\r\n") {
					crlf = true
				} else if strings.Contains(raw, "\n") {
					lf = true
				}
				if len(raw) > 1 && mustQuote(raw[1:len(raw)-1], w.sep) {
					continue // it has to
				}
			}
			kinds := []quoteKind{{c, int(kind)}, {-1, int(kind)}}
			if kind != grid.Empty {
				kinds = append(kinds, quoteKind{-1, -1})
			}
			for _, k := range kinds {
				n := at[k]
				n[in]++
				at[k] = n
			}
		}
	}
	if crlf != lf {
		w.inner = map[bool]string{true: "\r\n", false: "\n"}[crlf]
	}
	return q
}

// likes tells whether the file would put a new field in quotes that needs none:
// as the one it takes the place of, as those of its kind in its column, as those of
// its kind, or as all.
func (w *writer) likes(row, col int, kind, old grid.Kind, raw string) bool {
	q := w.quoted()
	if raw != "" && kind == old {
		if raw[0] != '"' {
			return false
		}
		if len(raw) > 1 && !mustQuote(raw[1:len(raw)-1], w.sep) {
			return true
		}
	}
	at := q.body
	if row == 0 || len(at) == 0 {
		at = q.head
	}
	asked := []quoteKind{{-1, int(kind)}, {-1, -1}}
	if kind == grid.Empty {
		asked = asked[:1] // what holds something tells nothing of it
	}
	if col >= 0 {
		asked = append([]quoteKind{{col, int(kind)}}, asked...)
	}
	for _, k := range asked {
		if n := at[k]; n[0]+n[1] > 0 {
			return n[0] > n[1]
		}
	}
	return false
}

// Trail follows the lines of a file through edits, for Origin.
type Trail struct{ Rows, Cols []int32 }

// Trail begins where the file's lines are.
func (f *File) Trail() *Trail { return &Trail{upTo(len(f.rows)), upTo(f.most())} }

// most is how many fields the longest row has.
func (f *File) most() int {
	n := 0
	for _, r := range f.rows {
		n = max(n, r.fields)
	}
	return n
}

// Lines is n lines put in before at, or -n taken out from there.
func (t *Trail) Lines(cols bool, at, n int) {
	list := &t.Rows
	if cols {
		list = &t.Cols
	}
	i := at - 1
	switch {
	case i < 0 || i >= len(*list):
	case n > 0:
		*list = slices.Insert(*list, i, make([]int32, n)...)
	default:
		*list = slices.Delete(*list, i, min(i-n, len(*list)))
	}
}

// Sorted is rows from the given one on that changed places: the i-th went to
// where the to[i]-th was.
func (t *Trail) Sorted(from int, to []int) {
	for len(t.Rows) < from-1+len(to) {
		t.Rows = append(t.Rows, 0)
	}
	was := slices.Clone(t.Rows)
	for i, k := range to {
		t.Rows[from-1+k] = was[from-1+i]
	}
}
