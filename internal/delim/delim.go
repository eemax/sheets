// Package delim reads and writes delimited text files (CSV, TSV) as
// workbooks of one sheet. It keeps what a file looks like: its delimiter,
// encoding, byte order mark, line endings and decimal comma, and rows an
// edit left alone stay exactly as they were.
package delim

import (
	"bytes"
	"fmt"
	"path/filepath"
	"runtime"
	"strings"
	"unicode/utf8"

	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/charmap"
	"golang.org/x/text/encoding/unicode"
)

// Dialect is how a file writes its rows.
type Dialect struct {
	Comma        rune
	CRLF         bool
	BOM          bool
	Encoding     string // utf-8, utf-16le, utf-16be or windows-1252
	DecimalComma bool   // numbers are written 1.234,56 (with ; between fields)
	FinalNewline bool   // the last row ends with a line break
	// Plain writes numbers without thousands separators or currency
	// symbols, as sheets shows them (ISO dates, 12%): for data to hand to
	// other programs. Otherwise they are written as typed (1,200, $5.50).
	Plain bool
}

// File is a delimited file as read. A blank line is an empty row, as in
// Excel. It keeps the file's text and where its rows are in it: a row's
// fields are split again when they are wanted (see split.go).
type File struct {
	Dialect Dialect
	// Broken: its text holds characters cut in half, as UTF-16 can, which are
	// read as U+FFFD and written so.
	Broken bool
	text   string
	rows   []span
	tail   string // blank lines after the last row
	width  int    // the usual number of fields in a row
	used   int    // the last column with a field that is not empty
	// sheet and looks are its values, once made to be edited (Editing), and
	// the format each was written in, by its cell's Fmt. Encode compares
	// with them: nothing may change them.
	sheet *grid.Sheet
	looks []grid.Format
}

// span is a row in a file's text, its line break included, and how many
// fields it has.
type span struct{ from, to, fields int }

// Len is the number of rows, and Row the fields of one, from 0.
func (f *File) Len() int           { return len(f.rows) }
func (f *File) Cols() int          { return f.used } // up to the last field that holds something
func (f *File) Row(i int) []string { return f.fields(i, nil) }

func (f *File) fields(i int, buf []string) []string {
	sp := f.rows[i]
	if sp.fields == 0 {
		return buf[:0]
	}
	buf, _ = splitRow(buf[:0], f.text[sp.from:], f.Dialect.Comma)
	return buf
}

func (f *File) raw(i int) string { return f.text[f.rows[i].from:f.rows[i].to] }

// DefaultDialect is the dialect of a new file at path: tabs for .tsv,
// commas otherwise; UTF-8 without a byte order mark; LF line breaks.
func DefaultDialect(path string) Dialect {
	d := Dialect{Comma: ',', Encoding: "utf-8", FinalNewline: true}
	if strings.EqualFold(filepath.Ext(path), ".tsv") {
		d.Comma = '\t'
	}
	return d
}

// Parse reads a delimited file. path's extension decides between commas
// and tabs (.tsv); a .csv file using semicolons, tabs or pipes instead is
// recognised by its first lines.
func Parse(data []byte, path string) (*File, error) { return ParseAs(data, path, nil) }

// ParseAs reads a file whose dialect is known, as that of the version it was
// written over: what is left in it may no longer show it. nil: it is not.
func ParseAs(data []byte, path string, known *Dialect) (*File, error) {
	text, enc, bom, err := decode(data, known)
	if err != nil {
		return nil, err
	}
	f := &File{Dialect: Dialect{Encoding: enc, BOM: bom}}
	if enc == "utf-16le" || enc == "utf-16be" {
		again, err := f.Dialect.bytes([]byte(text))
		f.Broken = err != nil || !bytes.Equal(again, data)
	}
	if known != nil {
		f.Dialect = *known
		f.Dialect.Encoding, f.Dialect.BOM = enc, bom
	} else {
		f.Dialect.Comma = sniff(text, path)
		f.Dialect.CRLF = strings.Contains(firstLine(text), "\r\n")
	}
	f.Dialect.FinalNewline = text == "" || strings.HasSuffix(text, "\n")
	f.text = text
	widths := map[int]int{}
	var row []string
	at := 0
	for {
		// encoding/csv, whose reading this is, skips blank lines; each is an
		// empty row here.
		blanks := len(f.rows)
		from := at
		for n := lineBreak(text[at:]); n > 0; n = lineBreak(text[at:]) {
			f.rows = append(f.rows, span{from: at, to: at + n})
			at += n
		}
		if at == len(text) || text[at:] == "\r" {
			f.rows = f.rows[:blanks] // after the last row
			f.tail = text[from:]
			break
		}
		var n int
		if row, n = splitRow(row[:0], text[at:], f.Dialect.Comma); n < 0 {
			return nil, fmt.Errorf("%s has a line of more than %d columns, and a sheet holds %d: is it the right file, with the right delimiter?", path, mostFields, grid.MaxCols)
		}
		f.rows = append(f.rows, span{at, at + n, len(row)})
		at += n
		widths[len(row)]++
		for c := len(row); c > f.used; c-- {
			if row[c-1] != "" {
				f.used = c
				break
			}
		}
	}
	if known == nil {
		f.Dialect.DecimalComma = f.Dialect.Comma == ';' && f.decimalComma()
	}
	for w, n := range widths {
		if n > widths[f.width] || n == widths[f.width] && w > f.width {
			f.width = w
		}
	}
	return f, nil
}

func firstLine(s string) string {
	if i := strings.IndexByte(s, '\n'); i >= 0 {
		return s[:i+1]
	}
	return s
}

// decode turns a file's bytes into text: UTF-8 (with or without a byte
// order mark), UTF-16 with one, or else Windows-1252, the usual encoding
// of CSV files Excel saves on Windows, which it stays where it is known to be:
// one without a letter beyond ASCII left reads as UTF-8 too.
func decode(data []byte, known *Dialect) (text, enc string, bom bool, err error) {
	switch {
	case bytes.HasPrefix(data, []byte{0xEF, 0xBB, 0xBF}):
		return string(data[3:]), "utf-8", true, nil
	case bytes.HasPrefix(data, []byte{0xFF, 0xFE}):
		b, err := unicode.UTF16(unicode.LittleEndian, unicode.ExpectBOM).NewDecoder().Bytes(data)
		return string(b), "utf-16le", true, err
	case bytes.HasPrefix(data, []byte{0xFE, 0xFF}):
		b, err := unicode.UTF16(unicode.BigEndian, unicode.ExpectBOM).NewDecoder().Bytes(data)
		return string(b), "utf-16be", true, err
	case utf8.Valid(data) && (known == nil || known.Encoding != "windows-1252"):
		return string(data), "utf-8", false, nil
	}
	return fromANSI(data), "windows-1252", false, nil
}

// fromANSI reads windows-1252 text. The five bytes it has no letter for are the
// control characters of their number, as Windows and Excel read them, so that they
// are written again as they were.
func fromANSI(data []byte) string {
	var b strings.Builder
	b.Grow(len(data) + len(data)/8)
	for _, c := range data {
		if r := charmap.Windows1252.DecodeByte(c); r != utf8.RuneError {
			b.WriteRune(r)
		} else {
			b.WriteRune(rune(c))
		}
	}
	return b.String()
}

// toANSI writes it; the first letter it has no byte for is given where there is one.
func toANSI(text []byte) (out []byte, no rune, ok bool) {
	out = make([]byte, 0, len(text))
	for len(text) > 0 {
		r, n := utf8.DecodeRune(text)
		text = text[n:]
		switch c, is := charmap.Windows1252.EncodeRune(r); {
		case is:
			out = append(out, c)
		case r >= 0x80 && r < 0xA0 && charmap.Windows1252.DecodeByte(byte(r)) == utf8.RuneError:
			out = append(out, byte(r))
		default:
			return nil, r, false
		}
	}
	return out, 0, true
}

func encoder(d Dialect) *encoding.Encoder {
	switch d.Encoding {
	case "utf-16le":
		return unicode.UTF16(unicode.LittleEndian, unicode.UseBOM).NewEncoder()
	case "utf-16be":
		return unicode.UTF16(unicode.BigEndian, unicode.UseBOM).NewEncoder()
	}
	return nil
}

// sniff picks the delimiter: tabs for .tsv, and otherwise the candidate
// that splits the first lines into the same number of fields, most of
// them. One the first line lacks counts for less: a header rarely holds
// numbers, so it tells semicolons from the decimal commas of a column of
// numbers.
func sniff(text, path string) rune {
	if strings.EqualFold(filepath.Ext(path), ".tsv") {
		return '\t'
	}
	var lines []string
	for _, l := range strings.SplitN(text, "\n", 12) {
		if strings.TrimSpace(l) != "" {
			lines = append(lines, l)
		}
	}
	if len(lines) > 10 {
		lines = lines[:10] // the last may be cut short
	}
	best, bestScore := ',', 0
	for _, c := range []rune{',', ';', '\t', '|'} {
		counts := map[int]int{}
		for _, l := range lines {
			counts[countOutsideQuotes(l, c)]++
		}
		n, most := 0, 0
		for k, v := range counts {
			if k > 0 && (v > most || v == most && k > n) {
				n, most = k, v
			}
		}
		score := most * 100 / max(len(lines), 1)
		if len(lines) > 1 && countOutsideQuotes(lines[0], c) == 0 {
			score /= 2
		}
		if n > 0 && score > bestScore {
			best, bestScore = c, score
		}
	}
	return best
}

func countOutsideQuotes(l string, c rune) int {
	n, quoted := 0, false
	for _, r := range l {
		switch {
		case r == '"':
			quoted = !quoted
		case r == c && !quoted:
			n++
		}
	}
	return n
}

// decimalComma tells whether numbers use a decimal comma: some fields read
// like 3,5 and none like 3.5. A mark followed by three digits (1,234 or
// 1.234) could group thousands either way, and tells nothing.
func (f *File) decimalComma() bool {
	comma := false
	var row []string
	for i := range f.rows {
		row = f.fields(i, row)
		for _, s := range row {
			s = strings.TrimSpace(s)
			if numberWith(s, ',', '.') {
				comma = true
			} else if numberWith(s, '.', ',') {
				return false
			}
		}
	}
	return comma
}

// numberWith tells whether s is a number with dec as its decimal mark (and
// group between thousands) whose decimal part is not three digits long.
func numberWith(s string, dec, group byte) bool {
	s = strings.TrimLeft(s, "+-")
	i := strings.LastIndexByte(s, dec)
	if i <= 0 || i == len(s)-1 || len(s)-i-1 == 3 || strings.IndexByte(s[:i], dec) >= 0 {
		return false
	}
	for _, r := range s[i+1:] {
		if r < '0' || r > '9' {
			return false
		}
	}
	for _, r := range s[:i] {
		if (r < '0' || r > '9') && byte(r) != group {
			return false
		}
	}
	return true
}

// Value reads a field as a typed value, the way sheets reads typed input:
// numbers, dates, percentages, currency. A field starting with = stays text:
// a CSV file holds values, not formulas.
func (d Dialect) Value(field string) input.Value {
	if d.DecimalComma {
		// Only a number reads with its marks swapped: 3.5.1 stays 3.5.1.
		if swapped := swapMarks(field); swapped != field {
			if v := input.Parse(swapped, false); v.Kind == grid.Number {
				return v
			}
		}
	}
	v := input.Parse(field, false)
	if v.Formula != "" {
		return input.Value{Kind: grid.Text, Text: field}
	}
	return v
}

// swapMarks turns 1.234,56 into 1,234.56 in a field that is a number (in
// a file with decimal commas), and leaves other fields alone.
func swapMarks(field string) string {
	t := strings.TrimSpace(field)
	core := strings.TrimRight(strings.TrimLeft(t, "+-$€£¥ "), "%€ ")
	if core == "" || strings.Trim(core, "0123456789.,") != "" || !strings.ContainsAny(core, ".,") {
		return field
	}
	return strings.NewReplacer(".", ",", ",", ".").Replace(field)
}

// Workbook is the file as a workbook of one sheet, named sheet.
func (f *File) Workbook(sheet string) *grid.Workbook { return f.workbook(sheet, false) }

// Editing is the file as a workbook to change and write back: a plain
// number also carries the decimals it was written with, which a new value
// in its cell keeps (see look). The cells stay the file's (Encode reads
// them): an editor copies a row before it changes it.
func (f *File) Editing(sheet string) *grid.Workbook {
	wb := f.workbook(sheet, true)
	f.sheet, f.looks = wb.Sheets[0], wb.Formats
	return wb
}

func (f *File) workbook(sheet string, decimals bool) *grid.Workbook {
	wb := &grid.Workbook{Format: "csv", Formats: []grid.Format{{}}}
	formats := map[grid.Format]uint16{{}: 0}
	s := grid.NewSheet(sheet)
	// Many rows are read side by side, some thousand at a time. A format has its
	// number by where it is first met, as if they were read one after the other.
	parts := make([]rowsMade, (len(f.rows)+rowsAtOnce-1)/rowsAtOnce)
	if len(parts) == 1 {
		parts[0] = f.make(0, len(f.rows), decimals)
	} else {
		var wg fault.Group
		turn := make(chan struct{}, runtime.GOMAXPROCS(0))
		for i := range parts {
			turn <- struct{}{}
			wg.Go("rows of a .csv file", func() {
				parts[i] = f.make(i*rowsAtOnce, min((i+1)*rowsAtOnce, len(f.rows)), decimals)
			}, func() { <-turn })
		}
		wg.Wait()
	}
	for i, p := range parts {
		now, same := make([]uint16, len(p.formats)), true
		for k, fm := range p.formats {
			n, ok := formats[fm]
			if !ok {
				n = uint16(len(wb.Formats))
				formats[fm] = n
				wb.Formats = append(wb.Formats, fm)
			}
			now[k], same = n, same && int(n) == k
		}
		for k, cells := range p.rows {
			if cells == nil {
				continue
			}
			for c := 0; !same && c < len(cells); c++ {
				cells[c].Fmt = now[cells[c].Fmt]
			}
			s.SetRow(i*rowsAtOnce+k+1, cells)
		}
	}
	wb.Sheets = []*grid.Sheet{s}
	return wb
}

var rowsAtOnce = 4096 // fewer in tests

// rowsMade are rows as cells, nil for one with nothing in it, and the formats their
// Fmt counts in.
type rowsMade struct {
	rows    [][]grid.Cell
	formats []grid.Format
}

// make reads rows from..to as cells.
func (f *File) make(from, to int, decimals bool) rowsMade {
	out := rowsMade{rows: make([][]grid.Cell, to-from), formats: []grid.Format{{}}}
	formats := map[grid.Format]uint16{{}: 0}
	var row []string
	var room []grid.Cell // for the rows to come: one allocation for many
	for r := from; r < to; r++ {
		row = f.fields(r, row)
		n := len(row)
		for n > 0 && row[n-1] == "" {
			n--
		}
		if n == 0 {
			continue
		}
		if len(room) < n {
			room = make([]grid.Cell, max(n, min(grid.Room, n*(to-r))))
		}
		cells := room[:n:n]
		room = room[n:]
		for c, field := range row[:n] {
			if field == "" {
				continue
			}
			v := f.Dialect.Value(field)
			cell := &cells[c]
			cell.Kind, cell.Text, cell.Num, cell.Bool = v.Kind, v.Text, v.Num, v.Bool
			fm := v.Fmt
			if decimals {
				fm = look(v)
			}
			if v.Kind == grid.Number && fm.Kind != grid.General {
				i, ok := formats[fm]
				if !ok {
					i = uint16(len(out.formats))
					formats[fm] = i
					out.formats = append(out.formats, fm)
				}
				cell.Fmt = i
			}
		}
		out.rows[r-from] = cells
	}
	return out
}

// look is the format a field shows its number in: as typed (1,200,
// $5.50, 12%), and a plain number with the decimals it was written with,
// so that a new value there keeps them (80,48 raised to 84,50, not 84,5).
func look(v input.Value) grid.Format {
	if v.Kind == grid.Number && v.Fmt.Kind == grid.General && v.Fmt.Decimals > 0 {
		if n := v.Fmt.Decimals; n < len(plainDecimals) {
			return plainDecimals[n]
		}
		return grid.ClassifyFormat("0." + strings.Repeat("0", v.Fmt.Decimals))
	}
	return v.Fmt
}

// plainDecimals are the formats of numbers with so many decimals, made once.
var plainDecimals = func() (fs [16]grid.Format) {
	for n := range fs {
		fs[n] = grid.ClassifyFormat("0." + strings.Repeat("0", n))
	}
	return fs
}()

// SheetName names the sheet of a file after it, as Excel does: its name
// without the extension, cut to 31 characters, without characters a sheet
// name cannot hold.
func SheetName(path string) string {
	base := strings.TrimSuffix(filepath.Base(path), filepath.Ext(path))
	base = strings.Map(func(r rune) rune {
		if strings.ContainsRune(`[]:*?/\`, r) {
			return '_'
		}
		return r
	}, base)
	base = strings.Trim(base, "'")
	if r := []rune(base); len(r) > 31 {
		base = string(r[:31])
	}
	if base == "" {
		base = "Sheet1"
	}
	return base
}

// Text writes a value as a field: the way sheets reads it back to the same
// value and format (ISO dates, 12%, $1,200.50).
func Text(v grid.Cell, f grid.Format, d Dialect, date1904 bool) string {
	var t string
	switch v.Kind {
	case grid.Text, grid.Error:
		return v.Text
	case grid.Bool:
		if v.Bool {
			return "TRUE"
		}
		return "FALSE"
	case grid.Number:
		if d.Plain {
			t = grid.Display(&v, f, date1904)
		} else {
			t = numberText(v.Num, f, date1904)
		}
		// A number someone put there keeps every digit; a result has the noise of binary
		// arithmetic behind the 15th.
		if v.Formula == "" && t == grid.FormatNumber(v.Num) {
			t = grid.WholeNumber(v.Num)
		}
		if v.Formula == "" && f.Kind == grid.Percent {
			t = grid.WholePercent(v.Num) + "%"
		}
	default:
		return ""
	}
	if d.DecimalComma && v.Kind == grid.Number && !f.Kind.IsTemporal() {
		t = strings.NewReplacer(".", ",", ",", ".").Replace(t)
	}
	return t
}

func numberText(n float64, f grid.Format, date1904 bool) string {
	switch f.Kind {
	case grid.Date, grid.DateTime, grid.Time:
		return grid.FormatTemporal(n, f.Kind, date1904)
	case grid.Percent:
		return grid.FormatNumber(n*100) + "%"
	case grid.Integer, grid.Decimal:
		if !groups(f) {
			return fixed(n, f.Decimals)
		}
		return grouped(n, f.Decimals)
	case grid.Currency:
		sym := f.Symbol
		if sym == "" {
			sym = "$"
		}
		neg := n < 0
		body := grouped(abs(n), f.Decimals)
		t := sym + body
		if !prefixSymbol[sym] {
			t = body + " " + sym
		}
		if neg {
			t = "-" + t
		}
		return t
	}
	return grid.FormatNumber(n)
}

// sameLook tells whether a field read as format a shows a value the way
// format b does.
func sameLook(a, b grid.Format, kind grid.Kind) bool {
	if kind != grid.Number {
		return true
	}
	return a.Kind == b.Kind && a.Decimals == b.Decimals && a.Symbol == b.Symbol && groups(a) == groups(b)
}

// groups tells whether a format writes thousands separators: one typed
// with them (1,200), or whose code has them (#,##0.00, not 0.00).
func groups(f grid.Format) bool {
	if f.Code == "" {
		return true
	}
	digit := func(c byte) bool { return c == '0' || c == '#' || c == '?' }
	for i := 1; i+1 < len(f.Code); i++ {
		if f.Code[i] == ',' && digit(f.Code[i-1]) && digit(f.Code[i+1]) {
			return true
		}
	}
	return false
}

// fixed writes a number without thousands separators, with at least the
// given decimals (more when it has them).
func fixed(n float64, decimals int) string {
	s := grid.FormatNumber(n)
	if strings.ContainsAny(s, "eE") {
		return s
	}
	whole, frac, _ := strings.Cut(s, ".")
	for len(frac) < decimals {
		frac += "0"
	}
	if frac != "" {
		whole += "." + frac
	}
	return whole
}

// prefixSymbol are the currency symbols written before the number.
var prefixSymbol = map[string]bool{"$": true, "€": true, "£": true, "¥": true, "₹": true, "₽": true, "₩": true, "₺": true, "₪": true, "₫": true, "₱": true, "฿": true, "₴": true, "₦": true, "R$": true}

func abs(n float64) float64 {
	if n < 0 {
		return -n
	}
	return n
}

// grouped writes a number with thousands separators and at least the given
// decimals (more when it has them).
func grouped(n float64, decimals int) string {
	s := grid.FormatNumber(n)
	neg := strings.HasPrefix(s, "-")
	s = strings.TrimPrefix(s, "-")
	whole, frac, _ := strings.Cut(s, ".")
	if strings.ContainsAny(whole, "e") {
		return grid.FormatNumber(n)
	}
	for len(frac) < decimals {
		frac += "0"
	}
	var b strings.Builder
	for i, r := range whole {
		if i > 0 && (len(whole)-i)%3 == 0 {
			b.WriteByte(',')
		}
		b.WriteRune(r)
	}
	t := b.String()
	if frac != "" {
		t += "." + frac
	}
	if neg {
		t = "-" + t
	}
	return t
}
