package delim

import (
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// A CSV file says nothing of itself: which mark is the decimal one, what stands between the
// fields and what a field is are read from the text as a whole. So one value less, or more,
// can change how all others are read. Whatever is written is therefore read again as by one
// who knows nothing of it, and compared with what it should say.

// fixes are ways of writing a file so that it reads as meant, where it would not by itself.
type fixes struct {
	zero, zeroCol int  // the cell whose number gets a zero more, which shows the decimal mark
	quote         bool // fields that hold what could be a separator stand in quotes
	fence         bool // each row ends with a separator, which a file of one column has none of
}

// loss is a value that a field cannot say.
type loss struct {
	row, col int
	was      string // what it is: the text 12
	reads    string // what it reads back as: the number 12
	text     string // the field
}

// put writes a new field: the value in the format given, or, where that would read back as
// another, in the plainest way that does not.
func (w *writer) put(r, c int, v *grid.Cell, fm grid.Format, d Dialect, quoted bool) {
	t := Text(*v, fm, d, w.date1904)
	if !w.says(t, v, fm) {
		other := ""
		if v.Kind == grid.Number {
			for _, o := range []string{grid.WholeNumber(v.Num), long(v.Num), long(v.Num) + ".0"} {
				if o = w.d.marked(o); w.says(o, v, fm) {
					other = o
					break
				}
			}
		}
		if other != "" {
			t = other
		}
		if other == "" || w.d.Plain && isLess(v, fm) {
			w.lose(r, c, t, v, fm)
		}
	}
	w.field(w.zeroed(r, c, t), quoted)
}

// long is a number without an exponent.
func long(n float64) string {
	return strings.TrimSuffix(strings.TrimRight(fmt.Sprintf("%.340f", n), "0"), ".")
}

// zeroed gives the field of the cell that is to show the file's decimal mark a zero more.
func (w *writer) zeroed(r, c int, t string) string {
	if w.fix.zero != r || w.fix.zeroCol != c {
		return t
	}
	return withZero(t, w.mark())
}

func (w *writer) mark() string {
	if w.d.DecimalComma {
		return ","
	}
	return "."
}

// withZero adds a zero behind the decimals of a number written as a field, "" where it has no
// place for one.
func withZero(t, mark string) string {
	c := core(t)
	if c == "" {
		return ""
	}
	i := strings.LastIndex(t, c) + len(c)
	if !strings.Contains(c, mark) {
		return t[:i] + mark + "0" + t[i:]
	}
	return t[:i] + "0" + t[i:]
}

// says tells whether a field reads back as a value.
func (w *writer) says(t string, v *grid.Cell, fm grid.Format) bool {
	if v.Kind == grid.Text && (t == "" || t[0] > ' ' && t[0] < 0x80 && !strings.ContainsAny(t[:1], "0123456789+-.($RTtFf#")) {
		return true // most texts
	}
	x := w.d.Value(t)
	return same(v, fm, x.Kind, x.Num, x.Bool, x.Text, x.Fmt, w.date1904)
}

// isLess tells of a time below 0, which a file for others holds as a bare number: nobody reads
// -6:00 as one, Excel neither.
func isLess(v *grid.Cell, fm grid.Format) bool {
	return v.Kind == grid.Number && fm.Kind == grid.Time && v.Num < 0
}

// Reads tells whether a value typed as it is written in a file is that value again.
func Reads(v *grid.Cell, fm grid.Format, text string, date1904 bool) (input.Value, bool) {
	x := input.Parse(text, false)
	if x.Formula != "" {
		return x, false
	}
	return x, same(v, fm, x.Kind, x.Num, x.Bool, x.Text, x.Fmt, date1904)
}

// same tells whether what was read, a value and its format, is the value it should be. A
// result is as good as what is written of it, 15 digits at most; a date as the microsecond.
func same(v *grid.Cell, fm grid.Format, kind grid.Kind, num float64, yes bool, text string, as grid.Format, date1904 bool) bool {
	switch v.Kind {
	case grid.Number:
		if kind != grid.Number {
			return false
		}
		if as.Kind.IsTemporal() {
			if date1904 && as.Kind != grid.Time {
				num -= 1462
			}
			return fm.Kind.IsTemporal() && grid.SameTime(num, v.Num)
		}
		// A number no date has is one under a date's format too.
		if num == v.Num {
			return !fm.Kind.IsTemporal() || v.Num < 1 || v.Num >= grid.LastDay-1462
		}
		return v.Formula != "" && (math.Abs(num-v.Num) <= 1e-14*math.Abs(v.Num) || num == noiseless(v.Num, 1) || num == noiseless(v.Num, 100))
	case grid.Bool:
		return kind == grid.Bool && yes == v.Bool
	case grid.Error: // some Excel gives, and takes for none where they are typed: #SPILL!
		return (kind == grid.Error || kind == grid.Text) && text == v.Text
	case grid.Text:
		return kind == grid.Text && strings.ReplaceAll(text, "\r\n", "\n") == strings.ReplaceAll(v.Text, "\r\n", "\n") || v.Text == "" && kind == grid.Empty
	}
	return kind == grid.Empty || kind == grid.Text && text == ""
}

// noiseless is a result as Text writes it for others, without the noise of binary arithmetic:
// 100.01-100.05 is -0.04. by: 100 for a percentage.
func noiseless(v, by float64) float64 {
	n, _ := strconv.ParseFloat(grid.ShowNumber(v*by), 64)
	return n / by
}

func (w *writer) lose(r, c int, t string, v *grid.Cell, fm grid.Format) {
	x := w.d.Value(t)
	w.losses = append(w.losses, loss{r, c, called(v.Kind, *v, fm, w.date1904), called(x.Kind, grid.Cell{Kind: x.Kind, Num: x.Num, Bool: x.Bool, Text: x.Text}, x.Fmt, false), t})
}

// called names a value with its kind: the text 12, the date 2026-01-31.
func called(kind grid.Kind, c grid.Cell, f grid.Format, date1904 bool) string {
	t := ""
	switch kind {
	case grid.Error:
		return "the error " + c.Text
	case grid.Text:
		return "the text " + grid.Escape(grid.Truncate(c.Text, 40))
	case grid.Bool:
		return "the truth value " + grid.Display(&c, f, false)
	case grid.Number:
		t = "the number "
		if f.Kind.IsTemporal() {
			return map[grid.FormatKind]string{grid.Date: "the date ", grid.DateTime: "the date ", grid.Time: "the time "}[f.Kind] + grid.ExactTemporal(c.Num, f, date1904)
		}
		return t + grid.WholeNumber(c.Num)
	}
	return "nothing"
}

// readBack gives the file as bytes, once it reads as it should.
func (w *writer) readBack(rows int) ([]byte, []string, error) {
	var told []string
	if w.requote {
		told = append(told, "empty fields left alone in their rows now stand in quotes, so the rows are not lost as blank lines")
	}
	if len(w.losses) > 0 {
		if !w.d.Plain {
			return nil, nil, w.refusal()
		}
		told = append(told, w.lossesSaid())
	}
	out, bad, err := w.checked(rows)
	if err != nil {
		return nil, nil, err
	}
	if bad == nil {
		return out, told, nil
	}
	first := *bad
	for _, fix := range w.ways(rows) {
		w.fix = fix
		if err := w.again(rows); err != nil {
			return nil, nil, err
		}
		if out, now, err := w.checked(rows); err != nil {
			return nil, nil, err
		} else if now == nil {
			return out, append(told, w.fixSaid(first)), nil
		}
	}
	why := fmt.Sprintf("%s would be read back as %s, for what is left in the file does not show %s", first.was, first.reads, w.unclear())
	at := grid.CellName(first.row, first.col)
	if !w.d.Plain {
		return nil, nil, fmt.Errorf("%s: %s; nothing was saved. Convert the file to .xlsx, which keeps what each value is", at, why)
	}
	w.fix = fixes{}
	if err := w.again(rows); err != nil {
		return nil, nil, err
	}
	out, err = w.d.bytes(w.out)
	return out, append(told, at+": "+why), err
}

func (w *writer) unclear() string {
	switch w.d.Comma {
	case ';':
		return "that ; stands between its fields, or which mark is the decimal one"
	case '\t':
		return "that tabs stand between its fields"
	}
	return fmt.Sprintf("that %c stands between its fields", w.d.Comma)
}

func (w *writer) again(rows int) error {
	w.out, w.losses = w.out[:0], nil
	if w.f == nil {
		return w.fresh(rows)
	}
	return w.rows(w.is)
}

func (w *writer) fixSaid(first loss) string {
	var did []string
	if w.fix.zero > 0 {
		did = append(did, grid.CellName(w.fix.zero, w.fix.zeroCol)+" is written with a zero more, to show the file's decimal mark")
	}
	if w.fix.fence {
		did = append(did, fmt.Sprintf("each row ends with a %q now, to show what stands between the file's fields", w.sep))
	}
	if w.fix.quote {
		did = append(did, "values that hold a , ; | or tab stand in quotes now")
	}
	return fmt.Sprintf("%s: without that, %s would be read back as %s", strings.Join(did, ", and "), grid.CellName(first.row, first.col), first.reads)
}

func (w *writer) refusal() error {
	l := w.losses[0]
	more := ""
	if n := len(w.losses) - 1; n > 0 {
		more = fmt.Sprintf(" (and %d more like it)", n)
	}
	how := "convert the file to .xlsx to keep it"
	if strings.HasPrefix(l.was, "the text ") {
		how = "give " + l.reads + " instead (without a ' or --raw; a formula in VALUE()), or convert the file to .xlsx to keep the text"
	}
	return fmt.Errorf("%s: a CSV file cannot say that this is %s%s, which is read back from it as %s; nothing was saved: %s", grid.CellName(l.row, l.col), l.was, more, l.reads, how)
}

func (w *writer) lossesSaid() string {
	l := w.losses[0]
	var cells []string
	for _, l := range w.losses[:min(12, len(w.losses))] {
		cells = append(cells, grid.CellName(l.row, l.col))
	}
	if n := len(w.losses) - len(cells); n > 0 {
		cells = append(cells, fmt.Sprintf("and %d more", n))
	}
	return fmt.Sprintf("a CSV file does not say what kind of value it holds: %s, in %s, is read back as %s (%s)", l.was, grid.CellName(l.row, l.col), l.reads, strings.Join(cells, ", "))
}

// checked reads the actual bytes to be saved, as a new reader would. Even
// when the dialect hasn't changed, a row now first may have lost its first
// character to a byte order mark, or the file may no longer read at all.
func (w *writer) checked(rows int) ([]byte, *loss, error) {
	b, err := w.d.bytes(w.out)
	if err != nil {
		return nil, nil, err
	}
	if w.d.Plain && !slices.Contains(separators, w.d.Comma) && !w.d.Tabs {
		return b, nil, nil // a separator asked for, for another program
	}
	f, err := Parse(b, map[bool]string{true: "a.tsv", false: "a.csv"}[w.d.Tabs])
	if err != nil {
		return nil, nil, fmt.Errorf("the file cannot be read back; nothing was saved: %w", err)
	}
	if f.Open > 0 {
		return nil, nil, input.OpenQuote(f.Open)
	}
	if f.directive != "" && w.directive == "" {
		return nil, nil, fmt.Errorf("the first row would be read as a sep= directive, not as data; nothing was saved. Quote the first field or keep a heading above it")
	}
	if !w.d.Plain && f.text != string(w.out) {
		return nil, nil, fmt.Errorf("the file's encoding or byte order mark would change its text on reading it back; nothing was saved. Convert the file to .xlsx to keep the text")
	}
	// A repair (such as a final separator) must not add a column
	// that an edit could not add, even an empty one.
	if w.limit > 0 {
		for r, row := range f.rows {
			if row.fields > w.limit {
				return b, &loss{row: r + 1, col: w.limit + 1, was: "the end of the row", reads: "another field"}, nil
			}
		}
	}
	if w.d.Plain && f.text == string(w.out) && f.Dialect.Comma == w.d.Comma && f.Dialect.DecimalComma == w.d.DecimalComma {
		return b, nil, nil // export for another program: each field was tried by itself
	}
	bad, err := w.misread(f, rows)
	if err != nil {
		return nil, nil, err
	}
	if bad == nil && w.f != nil {
		if err := w.spellings(f); err != nil {
			return nil, nil, err
		}
	}
	return b, bad, nil
}

// spellings compares the actual fields, not just the values they parse to.
// Different digits of a long percentage, for instance, can give the same
// double. Whole rows that match need no splitting.
func (w *writer) spellings(f *File) error {
	var before, after []string
	for i, row := range w.is {
		if row.from < 0 || i < f.Len() && w.f.raw(int(row.from)) == f.raw(i) && !w.moved {
			continue
		}
		before, _, _ = w.f.raws(int(row.from), before[:0])
		after = after[:0]
		if i < f.Len() {
			after, _, _ = f.raws(i, after)
		}
		for j, col := range w.colFrom {
			at := int(col) - 1
			if at < 0 || at >= len(before) || j < len(after) && before[at] == after[j] {
				continue
			}
			if w.requote && j == 0 && before[at] == "" && len(after) == 1 && after[0] == `""` {
				continue // the only spelling of an empty field alone in its row
			}
			was := w.f.sheet.Get(int(row.from)+1, at+1)
			now := key{}
			if j < w.cols {
				v, _, err := w.value(i+1, j+1)
				if err != nil {
					return err
				}
				now = keyOf(&v)
			}
			if keyOf(&was) == now && (j < len(after) || before[at] != "") {
				return fmt.Errorf("%s: writing the file would change the spelling of an unchanged field; nothing was saved", grid.CellName(i+1, j+1))
			}
		}
	}
	return nil
}

// misread is the first cell that reads otherwise than it should, nil for none.
func (w *writer) misread(f *File, rows int) (*loss, error) {
	var row []string
	var lost map[[2]int]bool
	if w.d.Plain && len(w.losses) > 0 {
		lost = map[[2]int]bool{}
		for _, l := range w.losses {
			lost[[2]int{l.row, l.col}] = true
		}
	}
	for r := 1; r <= max(rows, len(f.rows)); r++ {
		row = row[:0]
		if r <= len(f.rows) {
			row = f.fields(r-1, row)
		}
		for c := 1; c <= max(w.cols, len(row)); c++ {
			v, fm := grid.Cell{}, grid.Format{}
			if r <= rows && c <= w.cols {
				var err error
				if v, fm, err = w.value(r, c); err != nil {
					return nil, err
				}
			}
			field := ""
			if c <= len(row) {
				field = row[c-1]
			}
			x := f.Dialect.Value(field)
			ok := same(&v, fm, x.Kind, x.Num, x.Bool, x.Text, x.Fmt, w.date1904)
			// Rounding a new date or normalising a line break is no
			// excuse for changing a value the file already held.
			if ok && (v.Num != x.Num || v.Text != x.Text || v.Kind != x.Kind) && w.stands(r, c, &v) {
				ok = false
			}
			if !ok && !lost[[2]int{r, c}] {
				return &loss{r, c, called(v.Kind, v, fm, w.date1904), called(x.Kind, grid.Cell{Kind: x.Kind, Num: x.Num, Bool: x.Bool, Text: x.Text}, x.Fmt, false), field}, nil
			}
		}
	}
	return nil, nil
}

// ways are the fixes to try, the smallest change first.
func (w *writer) ways(rows int) []fixes {
	out := []fixes{{fence: true}, {quote: true}, {quote: true, fence: true}}
	if w.d.Comma == ';' {
		if r, c := w.anchor(rows); r > 0 {
			out = append([]fixes{{zero: r, zeroCol: c}}, append(out, fixes{zero: r, zeroCol: c, fence: true})...)
		}
	}
	return out
}

// anchor is a changed number that can show the file's decimal mark by
// a zero more. Prefer one with decimals, then one with grouped thousands.
func (w *writer) anchor(rows int) (row, col int) {
	best := 0
	for r := 1; r <= rows; r++ {
		for c := 1; c <= w.cols; c++ {
			v, fm, err := w.value(r, c)
			if err != nil {
				return 0, 0
			}
			if v.Kind != grid.Number || fm.Kind.IsTemporal() || math.Abs(v.Num) >= 1e15 || w.stands(r, c, &v) {
				continue
			}
			rank := 1
			if v.Num != math.Trunc(v.Num) || fm.Kind == grid.Percent && v.Num*100 != math.Trunc(v.Num*100) {
				rank = 3
			} else if math.Abs(v.Num) >= 1000 && fm.Kind != grid.General && groups(fm) {
				rank = 2
			}
			if rank > best {
				if best, row, col = rank, r, c; best == 3 {
					return row, col
				}
			}
		}
	}
	return row, col
}

// stands tells whether a cell holds what the file has in its place.
func (w *writer) stands(r, c int, v *grid.Cell) bool {
	if w.f == nil || r > len(w.is) || w.is[r-1].from < 0 {
		return false
	}
	at := w.colOf(c)
	if at < 0 {
		return false
	}
	was := w.f.sheet.At(int(w.is[r-1].from)+1, at+1)
	return was != nil && keyOf(was) == keyOf(v)
}
