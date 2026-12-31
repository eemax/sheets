package delim

import (
	"errors"
	"fmt"
	"hash/maphash"
	"math"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// ErrUnknown is returned for a cell whose value is unknown (a formula the
// sheets calculator cannot compute).
var ErrUnknown = errors.New("value unknown")

// key identifies a value, to recognise the fields no edit changed. Its format
// does not count: 0.12 and 12% are one value.
type key struct {
	kind grid.Kind
	bits uint64 // of a number; 1 for TRUE
	text string
}

func keyOf(c *grid.Cell) key {
	switch c.Kind {
	case grid.Number:
		return key{kind: grid.Number, bits: math.Float64bits(c.Num)}
	case grid.Bool:
		k := key{kind: grid.Bool}
		if c.Bool {
			k.bits = 1
		}
		return k
	case grid.Text, grid.Error:
		return key{kind: c.Kind, text: c.Text}
	}
	return key{}
}

var seed = maphash.MakeSeed()

// rowHash is the same for rows of the same values; empty cells at the end do
// not count.
func rowHash(keys []key) uint64 {
	h := uint64(14695981039346656037)
	for _, k := range keys {
		x := k.bits + uint64(k.kind)*0x9E3779B97F4A7C15
		if k.text != "" {
			x ^= maphash.String(seed, k.text)
		}
		h = (h ^ x ^ x>>32) * 1099511628211
		h ^= h >> 29
	}
	return h
}

func trimmed(keys []key) []key {
	for len(keys) > 0 && keys[len(keys)-1] == (key{}) {
		keys = keys[:len(keys)-1]
	}
	return keys
}

// keysOf are the values of row i of the file as read, from 0.
func (f *File) keysOf(i int, buf []key) []key {
	buf = buf[:0]
	cells := f.sheet.Row(i + 1)
	for c := range cells {
		buf = append(buf, keyOf(&cells[c]))
	}
	return trimmed(buf)
}

// matcher finds rows of the file by their values: each row once, the first
// first.
type matcher struct {
	f     *File
	first map[uint64]int32
	next  []int32 // the next row of the same hash, -1 for none
	taken []bool
	buf   []key
}

func newMatcher(f *File, taken []bool) *matcher {
	m := &matcher{f: f, first: make(map[uint64]int32, len(f.rows)), next: make([]int32, len(f.rows)), taken: taken}
	for i := len(f.rows) - 1; i >= 0; i-- {
		m.buf = f.keysOf(i, m.buf)
		h := rowHash(m.buf)
		m.next[i] = -1
		if n, ok := m.first[h]; ok {
			m.next[i] = n
		}
		m.first[h] = int32(i)
	}
	return m
}

// take gives the first row of these values not taken yet, -1 for none.
func (m *matcher) take(keys []key) int32 {
	h := rowHash(keys)
	i, ok := m.first[h]
	if !ok {
		return -1
	}
	lead := true // the rows before i in the chain are all taken
	for ; i >= 0; i = m.next[i] {
		if m.taken[i] {
			continue
		}
		m.buf = m.f.keysOf(int(i), m.buf)
		if equalKeys(m.buf, keys) {
			m.taken[i] = true
			if lead {
				m.first[h] = i // look on from here next time
			}
			return i
		}
		lead = false
	}
	return -1
}

func equalKeys(a, b []key) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}

// texts gives the field a value had in the file: the first in its column that
// holds the value, or else the first in the file.
type texts struct {
	f      *File
	wanted map[key]bool
	inCol  map[colKey][2]int32 // row and column of the field
	any    map[key][2]int32
}

type colKey struct {
	col int32
	key key
}

// fewCells is up to how many cells written are looked up one by one. For more,
// only values that some field writes in a way of its own are (see odd).
const fewCells = 10000

// textsFor indexes the fields that cells to write may keep: those of the
// values in want, or, when that is nil, every value for which it matters.
func (f *File) textsFor(want map[key]bool, d Dialect, date1904 bool) *texts {
	t := &texts{f: f, wanted: want, inCol: map[colKey][2]int32{}, any: map[key][2]int32{}}
	if t.wanted == nil {
		t.wanted = f.odd(d, date1904)
	}
	if len(t.wanted) == 0 {
		return t
	}
	for i := range f.rows {
		cells := f.sheet.Row(i + 1)
		for c := range cells {
			k := keyOf(&cells[c])
			if k == (key{}) || !t.wanted[k] {
				continue
			}
			at := [2]int32{int32(i), int32(c)}
			if _, ok := t.inCol[colKey{int32(c), k}]; !ok {
				t.inCol[colKey{int32(c), k}] = at
			}
			if _, ok := t.any[k]; !ok {
				t.any[k] = at
			}
		}
	}
	return t
}

// odd are the values some field of the file writes otherwise than Text would
// in the format it shows (1e3, a true, +5). For any other value, the field it
// had and Text say the same, so there is nothing to look up.
func (f *File) odd(d Dialect, date1904 bool) map[key]bool {
	out := map[key]bool{}
	var row []string
	for i := range f.rows {
		cells := f.sheet.Row(i + 1)
		if len(cells) == 0 {
			continue
		}
		row = f.fields(i, row)
		for c := range cells {
			k := keyOf(&cells[c])
			if k == (key{}) || k.kind == grid.Text && k.text == row[c] || out[k] {
				continue
			}
			if Text(cells[c], f.looks[cells[c].Fmt], d, date1904) != row[c] {
				out[k] = true
			}
		}
	}
	return out
}

// keep is the field of the file that writes value v as the cell now shows it
// (in format fm), if there is one.
func (t *texts) keep(col int, v *grid.Cell, fm grid.Format) (string, bool) {
	k := keyOf(v)
	if !t.wanted[k] {
		return "", false
	}
	at, ok := t.inCol[colKey{int32(col), k}]
	for range 2 {
		if ok && sameLook(t.f.looks[t.f.sheet.Row(int(at[0]) + 1)[at[1]].Fmt], fm, v.Kind) {
			return t.f.Row(int(at[0]))[at[1]], true
		}
		at, ok = t.any[k]
	}
	return "", false
}

// Origin is the file a sheet was read from (with Editing), and where its lines
// went since: what of it is still there is written as it was.
type Origin struct {
	File *File
	// Cleared: none of its records remain, only the file's dialect
	// and separator directive. Do not match rows by value.
	Cleared bool
	// Rows and Cols tell of each row and column of the sheet which of the
	// file's it is, from 1, 0 for a new one; beyond their end all are new.
	// With nil Rows, match by value; nil Cols leaves each where it was.
	Rows, Cols []int32
}

// Encode writes the values of a sheet as a file of dialect d: every row
// from row 1, every column from A. value gives a cell's value, more than once if
// asked; it returns ErrUnknown for one sheets cannot know.
//
// orig, when given, is where the sheet comes from. A row that holds what it held
// there is written byte for byte, its line break included, and so is every
// field of the others that does: "a" keeps its quotes and 1,200 its comma. What
// is new is quoted as its neighbours are. A row that is not known to be one of the
// file's, and has the values of one that is gone, is written as that was.
//
// What is written is read again as anyone would who knows nothing of the file, and has to give
// every value back (see readback.go). Where it takes a way of its own for that, told says so;
// where there is none it is refused, or, in a file for other programs (Dialect.Plain), told.
func Encode(rows, cols int, value func(row, col int) (grid.Cell, grid.Format, error), d Dialect, orig *Origin, date1904 bool) (out []byte, told []string, err error) {
	if orig != nil && orig.File.Open > 0 {
		return nil, nil, input.OpenQuote(orig.File.Open)
	}
	if orig != nil && orig.File.Broken {
		return nil, nil, fmt.Errorf("the file is %s with broken characters; writing it would replace them with U+FFFD. Repair the text first; nothing was saved", orig.File.Dialect.Encoding)
	}
	w := &writer{d: d, sep: string(d.Comma), nl: "\n", date1904: date1904, value: value, cols: cols, width: cols}
	// Reading back with our own choice of separator cannot tell us if
	// it was right to put it at the end of every existing row. Count
	// inserted columns too, even when they hold nothing.
	if orig != nil && orig.File.Dialect.guess != "" {
		w.limit = orig.File.most()
		if max(cols, len(orig.Cols)) > w.limit {
			return nil, nil, fmt.Errorf("cannot add a column while the CSV separator is uncertain (%s); nothing was saved. Check the columns and convert to .xlsx first", orig.File.Dialect.guess)
		}
	}
	switch {
	case d.CRLF:
		w.nl = "\r\n"
	case d.CR:
		w.nl = "\r"
	}
	if w.inner = w.nl; d.CR {
		w.inner = "\n"
	}
	if orig != nil {
		w.directive = orig.File.directive
	}
	if orig == nil || orig.Cleared {
		err = w.fresh(rows)
	} else {
		err = w.over(rows, orig)
	}
	if err != nil {
		return nil, nil, err
	}
	return w.readBack(rows)
}

// bytes is a text in the file's encoding.
func (d Dialect) bytes(b []byte) ([]byte, error) {
	if d.Encoding == "windows-1252" {
		out, no, ok := toANSI(b)
		if !ok {
			return nil, fmt.Errorf("the file is %s text, which cannot hold %q; leave it out, or convert the file to .xlsx", d.Encoding, no)
		}
		return out, nil
	}
	if e := encoder(d); e != nil {
		enc, err := e.Bytes(b)
		if err != nil {
			one := encoder(d)
			for _, r := range string(b) {
				if _, err := one.String(string(r)); err != nil {
					return nil, fmt.Errorf("the file is %s text, which cannot hold %q; leave it out, or convert the file to .xlsx", d.Encoding, r)
				}
			}
			return nil, fmt.Errorf("writing %s: %w", d.Encoding, err)
		}
		return enc, nil
	}
	if d.BOM {
		b = append([]byte{0xEF, 0xBB, 0xBF}, b...)
	}
	return b, nil
}
