package delim

import (
	"bytes"
	"encoding/csv"
	"errors"
	"fmt"
	"hash/maphash"
	"math"
	"strings"

	"github.com/eemax/sheets/internal/grid"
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

func newMatcher(f *File) *matcher {
	m := &matcher{f: f, first: make(map[uint64]int32, len(f.rows)), next: make([]int32, len(f.rows)), taken: make([]bool, len(f.rows))}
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

// Encode writes the values of a sheet as a file of dialect d: every row
// from row 1, every column from A. orig, when given, is the file the
// sheet was read from (with Editing): a row whose values are those of one of
// its rows is written as that row was, byte for byte, and other values keep
// the text they had in it (1,200 stays 1,200). value gives a cell's value,
// more than once if asked; it returns ErrUnknown for one sheets cannot know.
func Encode(rows, cols int, value func(row, col int) (grid.Cell, grid.Format, error), d Dialect, orig *File, date1904 bool) ([]byte, error) {
	// Rows are as wide as the sheet's values, or as the file's rows were
	// when its columns did not change (a file can end each row with an
	// empty field).
	width := cols
	origUsed := cols    // columns the original file used
	var same []int32    // the row of the file each row is, -1 for none
	var fields *texts   // what the others' values were written as
	keys := []key(nil)  // of a row
	size := rows * cols // about
	if orig != nil {
		if orig.sheet == nil {
			orig.Editing("")
		}
		size = len(orig.text) + len(orig.text)/16
		if origUsed = orig.used; origUsed == cols {
			width = max(cols, orig.width)
		}
		m := newMatcher(orig)
		same = make([]int32, rows)
		want, other := map[key]bool{}, 0
		for r := range same {
			keys = keys[:0]
			for c := 1; c <= cols; c++ {
				v, _, err := value(r+1, c)
				if err != nil {
					return nil, err
				}
				keys = append(keys, keyOf(&v))
			}
			if same[r] = m.take(trimmed(keys)); same[r] >= 0 {
				continue
			}
			if other += cols; other > fewCells {
				want = nil
				continue
			}
			for _, k := range keys {
				want[k] = true
			}
		}
		if other > 0 {
			fields = orig.textsFor(want, d, date1904)
		}
	}
	nl := "\n"
	if d.CRLF {
		nl = "\r\n"
	}
	var out bytes.Buffer
	out.Grow(size)
	cw := csv.NewWriter(&out)
	cw.Comma = d.Comma
	cw.UseCRLF = d.CRLF
	record := make([]string, width)
	for r := 1; r <= rows; r++ {
		if orig != nil && same[r-1] >= 0 {
			i := int(same[r-1])
			line := strings.TrimRight(orig.raw(i), "\r\n")
			n := orig.rows[i].fields
			more := 0
			switch {
			case cols > origUsed && n > 0 && n < width:
				// The file gained columns: the row as it was, with empty
				// fields for them.
				more = width - n
			case cols < origUsed && n > width:
				// It lost them: the empty fields at the end go.
				for k := 0; k < n-width && strings.HasSuffix(line, string(d.Comma)); k++ {
					line = line[:len(line)-len(string(d.Comma))]
				}
			}
			out.WriteString(line)
			for range more {
				out.WriteRune(d.Comma)
			}
			out.WriteString(nl)
			continue
		}
		for c := 1; c <= cols; c++ {
			v, f, err := value(r, c)
			if err != nil {
				return nil, err
			}
			record[c-1] = ""
			if keyOf(&v) == (key{}) {
				continue
			}
			// A value the file held keeps the text it had, when that text
			// shows the value as the cell now does.
			t, ok := "", false
			if fields != nil {
				t, ok = fields.keep(c-1, &v, f)
			}
			if !ok {
				t = Text(v, f, d, date1904)
			}
			record[c-1] = t
		}
		if err := cw.Write(record); err != nil {
			return nil, err
		}
		cw.Flush()
	}
	b := out.Bytes()
	if orig != nil {
		b = append(b, orig.tail...)
	}
	if !d.FinalNewline {
		b = bytes.TrimSuffix(b, []byte(nl))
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
