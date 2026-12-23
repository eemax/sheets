package delim

import (
	"bytes"
	"encoding/csv"
	"fmt"
	"io"
	"math/rand"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// The plain way to read and write a CSV file: encoding/csv, and every field
// looked up by its value. It is what the fast way (split.go, encode.go) is
// held to, byte for byte.

type plainFile struct {
	Dialect Dialect
	Rows    [][]string
	raw     [][]byte // each row's bytes as the file holds them, line break included
	tail    []byte   // blank lines after the last row
	width   int      // the usual number of fields in a row
}

func plainParse(data []byte, path string) (*plainFile, error) {
	text, enc, bom, err := decode(data)
	if err != nil {
		return nil, err
	}
	f := &plainFile{Dialect: Dialect{Encoding: enc, BOM: bom}}
	f.Dialect.Comma = sniff(text, path)
	f.Dialect.CRLF = strings.Contains(firstLine(text), "\r\n")
	f.Dialect.FinalNewline = text == "" || strings.HasSuffix(text, "\n")
	cr := csv.NewReader(strings.NewReader(text))
	cr.Comma = f.Dialect.Comma
	cr.FieldsPerRecord = -1
	cr.LazyQuotes = true
	cr.ReuseRecord = false
	prev := 0
	for {
		rec, err := cr.Read()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, fmt.Errorf("reading %s: %w", filepath.Base(path), err)
		}
		off := int(cr.InputOffset())
		// encoding/csv skips blank lines; each is an empty row.
		raw := text[prev:off]
		for {
			n := 0
			switch {
			case strings.HasPrefix(raw, "\r\n"):
				n = 2
			case strings.HasPrefix(raw, "\n"):
				n = 1
			}
			if n == 0 {
				break
			}
			f.Rows = append(f.Rows, nil)
			f.raw = append(f.raw, []byte(raw[:n]))
			raw = raw[n:]
		}
		f.Rows = append(f.Rows, rec)
		f.raw = append(f.raw, []byte(raw))
		prev = off
	}
	f.tail = []byte(text[prev:])
	f.Dialect.DecimalComma = f.Dialect.Comma == ';' && plainDecimalComma(f.Rows)
	widths := map[int]int{}
	for _, row := range f.Rows {
		if len(row) > 0 {
			widths[len(row)]++
		}
	}
	for w, n := range widths {
		if n > widths[f.width] || n == widths[f.width] && w > f.width {
			f.width = w
		}
	}
	return f, nil
}

func plainDecimalComma(rows [][]string) bool {
	comma, point := 0, 0
	for _, row := range rows {
		for _, f := range row {
			f = strings.TrimSpace(f)
			if numberWith(f, ',', '.') {
				comma++
			} else if numberWith(f, '.', ',') {
				point++
			}
		}
	}
	return comma > 0 && point == 0
}

func plainKey(v grid.Cell) string {
	switch v.Kind {
	case grid.Number:
		return "n" + strconv.FormatFloat(v.Num, 'g', -1, 64)
	case grid.Bool:
		return map[bool]string{true: "b1", false: "b0"}[v.Bool]
	case grid.Text:
		return "t" + v.Text
	case grid.Error:
		return "e" + v.Text
	}
	return ""
}

func plainRowKey(keys []string) string {
	for len(keys) > 0 && keys[len(keys)-1] == "" {
		keys = keys[:len(keys)-1]
	}
	return strings.Join(keys, "\x1f")
}

func plainEncode(rows, cols int, value func(row, col int) (grid.Cell, grid.Format, error), d Dialect, orig *plainFile, date1904 bool) ([]byte, error) {
	// Rows of the original file by their values; texts by value, per column
	// first.
	byKey := map[string][]int{}
	textByCol := map[[2]string]string{}
	textByKey := map[string]string{}
	// Rows are as wide as the sheet's values, or as the file's rows were
	// when its columns did not change (a file can end each row with an
	// empty field).
	width := cols
	origUsed := cols // columns the original file used
	if orig != nil {
		used := 0
		for _, row := range orig.Rows {
			for c := len(row); c > used; c-- {
				if row[c-1] != "" {
					used = c
					break
				}
			}
		}
		if used == cols {
			width = max(cols, orig.width)
		}
		origUsed = used
		for i, row := range orig.Rows {
			keys := make([]string, len(row))
			for c, field := range row {
				v := orig.Dialect.Value(field)
				k := plainKey(grid.Cell{Kind: v.Kind, Text: v.Text, Num: v.Num, Bool: v.Bool})
				keys[c] = k
				if k == "" {
					continue
				}
				if _, ok := textByCol[[2]string{strconv.Itoa(c), k}]; !ok {
					textByCol[[2]string{strconv.Itoa(c), k}] = field
				}
				if _, ok := textByKey[k]; !ok {
					textByKey[k] = field
				}
			}
			rk := plainRowKey(keys)
			byKey[rk] = append(byKey[rk], i)
		}
	}
	nl := "\n"
	if d.CRLF {
		nl = "\r\n"
	}
	var out bytes.Buffer
	var line bytes.Buffer
	cw := csv.NewWriter(&line)
	cw.Comma = d.Comma
	cw.UseCRLF = d.CRLF
	for r := 1; r <= rows; r++ {
		keys := make([]string, cols)
		fields := make([]string, cols)
		for c := 1; c <= cols; c++ {
			v, f, err := value(r, c)
			if err != nil {
				return nil, err
			}
			k := plainKey(v)
			keys[c-1] = k
			// A value the file held keeps the text it had, when that text
			// shows the value as the cell now does.
			shows := func(t string, ok bool) bool {
				return ok && sameLook(look(orig.Dialect.Value(t)), f, v.Kind)
			}
			switch t, ok := textByCol[[2]string{strconv.Itoa(c - 1), k}]; {
			case k == "":
			case shows(t, ok):
				fields[c-1] = t
			default:
				if t, ok := textByKey[k]; shows(t, ok) {
					fields[c-1] = t
				} else {
					fields[c-1] = Text(v, f, d, date1904)
				}
			}
		}
		if q := byKey[plainRowKey(keys)]; len(q) > 0 {
			raw := orig.raw[q[0]]
			byKey[plainRowKey(keys)] = q[1:]
			line := string(bytes.TrimRight(raw, "\r\n"))
			n := len(orig.Rows[q[0]])
			switch {
			case cols > origUsed && n > 0 && n < width:
				// The file gained columns: the row as it was, with empty
				// fields for them.
				line += strings.Repeat(string(d.Comma), width-n)
			case cols < origUsed && n > width:
				// It lost them: the empty fields at the end go.
				for k := 0; k < n-width && strings.HasSuffix(line, string(d.Comma)); k++ {
					line = line[:len(line)-len(string(d.Comma))]
				}
			}
			out.WriteString(line)
			out.WriteString(nl)
			continue
		}
		for len(fields) < width {
			fields = append(fields, "")
		}
		line.Reset()
		if err := cw.Write(fields); err != nil {
			return nil, err
		}
		cw.Flush()
		out.Write(line.Bytes())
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
			for _, r := range string(b) {
				if _, err := encoder(d).String(string(r)); err != nil {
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

// oddCSV makes a file up, with what CSV files get wrong.
func oddCSV(rnd *rand.Rand) string {
	sep := []string{",", ",", ";", "\t", "|"}[rnd.Intn(5)]
	fields := []string{"", "", "a", "b c", "1", "1.0", "1,5", "2.50", "1e3", "+5", "1,200", "$5.50", "12%", "0.12", "2026-01-02", "2026-01-02 10:30", "TRUE", "true", "007", "'x", "' ", "é", "売上", " 1 ", " ", `"q"`, `"a ""b"" c"`, `"two` + "\n" + `lines"`, `"two` + "\r\n" + `lines"`, `x"y`, `"x"y`, `"`, `""`, `","`, "-0", "0", "5 kr", "(3)", "\r", "a\rb", "=A1", "#N/A"}
	some := fields[rnd.Intn(len(fields)-8):]
	var b strings.Builder
	cols := 1 + rnd.Intn(5)
	for range rnd.Intn(9) {
		if rnd.Intn(8) > 0 {
			n := cols
			if rnd.Intn(4) == 0 {
				n = 1 + rnd.Intn(6)
			}
			for c := range n {
				if c > 0 {
					b.WriteString(sep)
				}
				if rnd.Intn(3) == 0 {
					b.WriteString(fields[rnd.Intn(len(fields))])
				} else {
					b.WriteString(some[rnd.Intn(min(8, len(some)))])
				}
			}
		}
		b.WriteString([]string{"\n", "\n", "\n", "\r\n"}[rnd.Intn(4)])
	}
	s := b.String()
	if rnd.Intn(3) == 0 {
		s = strings.TrimSuffix(s, "\n")
	}
	return s
}

// TestAgainstPlain reads made-up files both ways, edits their values and
// writes them both ways.
func TestAgainstPlain(t *testing.T) {
	rounds := 60000
	if testing.Short() {
		rounds = 6000
	}
	rnd := rand.New(rand.NewSource(3))
	for i := range rounds {
		text := oddCSV(rnd)
		name := []string{"a.csv", "a.csv", "a.csv", "a.tsv"}[rnd.Intn(4)]
		want, err1 := plainParse([]byte(text), name)
		got, err2 := Parse([]byte(text), name)
		if err1 != nil || err2 != nil {
			t.Fatalf("%q: %v, %v", text, err1, err2)
		}
		if want.Dialect != got.Dialect || want.width != got.width || string(want.tail) != got.tail || len(want.Rows) != got.Len() {
			t.Fatalf("%q:\nplain %+v\ngot   %+v", text, want, got)
		}
		for r, row := range want.Rows {
			if string(want.raw[r]) != got.raw(r) || fmt.Sprintf("%q", row) != fmt.Sprintf("%q", got.Row(r)) && len(row)+len(got.Row(r)) > 0 {
				t.Fatalf("%q, row %d:\nplain %q %q\ngot   %q %q", text, r+1, row, want.raw[r], got.Row(r), got.raw(r))
			}
		}
		// The sheet, edited: cells set, rows and columns that moved.
		wb := got.Editing("a")
		s := wb.Sheets[0].Clone()
		used := s.Used()
		put := func(r, c int) {
			vs := []grid.Cell{{}, {Kind: grid.Number, Num: 1}, {Kind: grid.Number, Num: 1.5, Fmt: uint16(rnd.Intn(len(wb.Formats)))}, {Kind: grid.Number, Num: 1000}, {Kind: grid.Bool, Bool: true}, {Kind: grid.Text, Text: "x"}, {Kind: grid.Text, Text: `say "a"`}, {Kind: grid.Number, Num: 1200, Fmt: uint16(rnd.Intn(len(wb.Formats)))}}
			s.Set(r, c, vs[rnd.Intn(len(vs))])
		}
		for range rnd.Intn(3) {
			put(1+rnd.Intn(max(used.R2, 0)+2), 1+rnd.Intn(max(used.C2, 0)+2))
		}
		if n := used.R2; n > 1 && rnd.Intn(3) == 0 {
			a, b := s.Row(1+rnd.Intn(n)), s.Row(1+rnd.Intn(n))
			s.SetRow(1+rnd.Intn(n), b)
			s.SetRow(1+rnd.Intn(n), a)
		}
		shift := rnd.Intn(5) == 0
		used = s.Used()
		rows, cols := max(used.R2, 0), max(used.C2, 0)
		if used.Empty() {
			rows, cols = 0, 0
		}
		if shift {
			cols++
		}
		value := func(r, c int) (grid.Cell, grid.Format, error) {
			if shift {
				if c--; c == 0 {
					return grid.Cell{}, grid.Format{}, nil
				}
			}
			cell := s.Get(r, c)
			return cell, wb.FormatOf(&cell), nil
		}
		a, _ := plainEncode(rows, cols, value, want.Dialect, want, false)
		b, _ := Encode(rows, cols, value, got.Dialect, got, false)
		if string(a) != string(b) {
			t.Fatalf("round %d, %q edited:\nplain %q\ngot   %q", i, text, a, b)
		}
		// Every value looked up by what is odd in the file alone.
		few := got.textsFor(nil, got.Dialect, false)
		for r := 1; r <= rows; r++ {
			for c := 1; c <= cols; c++ {
				v, f, _ := value(r, c)
				if keyOf(&v) == (key{}) {
					continue
				}
				x, ok := got.textsFor(map[key]bool{keyOf(&v): true}, got.Dialect, false).keep(c-1, &v, f)
				if !ok {
					x = Text(v, f, got.Dialect, false)
				}
				y, ok := few.keep(c-1, &v, f)
				if !ok {
					y = Text(v, f, got.Dialect, false)
				}
				if x != y {
					t.Fatalf("%q: %v is %q looked up, %q by what is odd", text, v, x, y)
				}
			}
		}
	}
}
