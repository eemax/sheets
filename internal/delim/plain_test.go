package delim

import (
	"fmt"
	"math/rand"
	"strconv"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/testwork"
)

// The plain way to read a CSV file: one character after the other, as Excel does. It is what
// the fast way (input.Fields) is held to, byte for byte.

type plainFile struct {
	Dialect Dialect
	Rows    [][]string
	raw     [][]byte // each row's bytes as the file holds them, line break included
	tail    []byte   // blank lines after the last row
	open    bool     // a quote is never closed
	width   int      // the usual number of fields in a row
}

func plainParse(data []byte, path string) (*plainFile, error) {
	text, enc, bom, err := decode(data, nil)
	if err != nil {
		return nil, err
	}
	f := &plainFile{Dialect: Dialect{Encoding: enc, BOM: bom}}
	f.Dialect.Tabs = strings.HasSuffix(path, ".tsv")
	f.Dialect.Comma, f.Dialect.guess = sniff(text, f.Dialect.Tabs)
	f.Dialect.FinalNewline = text == "" || strings.HasSuffix(text, "\n") || strings.HasSuffix(text, "\r")
	var row []string
	var field []rune
	from, began, first := 0, 0, ""
	in, was := false, false // within quotes, or within a field that began with them
	rs := []rune(text)
	at := 0 // in bytes
	size := func(r rune) int { return len(string(r)) }
	end := func(n int) {
		f.Rows = append(f.Rows, row)
		f.raw = append(f.raw, []byte(text[from:at+n]))
		row, field, from, was = nil, nil, at+n, false
	}
	for i := 0; i < len(rs); i++ {
		r := rs[i]
		next := rune(0)
		if i+1 < len(rs) {
			next = rs[i+1]
		}
		switch {
		case in && r == '"' && next == '"':
			field = append(field, '"')
			i++
			at++
		case in && r == '"':
			in = false
		case in && r == '\r' && next == '\n':
		case in:
			field = append(field, r)
		case r == '"' && len(field) == 0 && !was && at == began:
			in, was = true, true
		case r == f.Dialect.Comma:
			row, field, was = append(row, string(field)), nil, false
			began = at + size(r)
		case r == '\n' || r == '\r':
			n := 1
			if r == '\r' && next == '\n' {
				n = 2
			}
			if first == "" {
				first = text[at : at+n]
			}
			if at > from {
				row = append(row, string(field))
			}
			end(n)
			i += n - 1
			at += n - 1
			began = at + 1
		default:
			field = append(field, r)
		}
		at += size(r)
	}
	f.open = in
	if at > from {
		row = append(row, string(field))
		end(0)
	}
	f.Dialect.CRLF, f.Dialect.CR = first == "\r\n", first == "\r"
	for n := len(f.Rows); n > 0 && f.Rows[n-1] == nil; n = len(f.Rows) {
		f.tail = append(append([]byte{}, f.raw[n-1]...), f.tail...)
		f.Rows, f.raw = f.Rows[:n-1], f.raw[:n-1]
	}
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
	if rnd.Intn(8) == 0 {
		s = strings.ReplaceAll(strings.ReplaceAll(s, "\r", ""), "\n", "\r")
	}
	return s
}

// TestAgainstPlain reads made-up files both ways, edits their values and
// writes them both ways.
func TestAgainstPlain(t *testing.T) {
	t.Parallel()
	rounds := testwork.Size(60000, 6000)
	if testing.Short() {
		rounds = 6000
	}
	rnd := rand.New(rand.NewSource(3))
	refused, uncertain := 0, 0
	defer func() {
		t.Logf("%d of %d refused for an uncertain separator, %d for other reasons", uncertain, rounds, refused)
		if refused > (rounds-uncertain)/50 {
			t.Errorf("%d of %d other edits are refused", refused, rounds-uncertain)
		}
	}()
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
		widest := 0
		for r, row := range want.Rows {
			widest = max(widest, len(row))
			if string(want.raw[r]) != got.raw(r) || fmt.Sprintf("%q", row) != fmt.Sprintf("%q", got.Row(r)) && len(row)+len(got.Row(r)) > 0 {
				t.Fatalf("%q, row %d:\nplain %q %q\ngot   %q %q", text, r+1, row, want.raw[r], got.Row(r), got.raw(r))
			}
		}
		if want.open != (got.Open > 0) {
			t.Fatalf("%q: a quote is never closed: %v, on line %d", text, want.open, got.Open)
		}
		if got.Open > 0 {
			if _, _, err := Encode(1, 1, nil, got.Dialect, &Origin{File: got}, false); err == nil {
				t.Fatalf("%q is written again", text)
			}
			continue
		}
		// Nothing edited: the file.
		wb0 := got.Editing("a")
		u := wb0.Sheets[0].Used()
		same, _, err := Encode(max(u.R2, 0), max(u.C2, 0), func(r, c int) (grid.Cell, grid.Format, error) {
			x := wb0.Sheets[0].Get(r, c)
			return x, wb0.FormatOf(&x), nil
		}, got.Dialect, &Origin{File: got}, false)
		if err != nil || string(same) != text {
			t.Fatalf("round %d, %q written back as %q (%v)", i, text, same, err)
		}
		// Every field as it stands.
		for r := range got.rows {
			raws, body, end := got.raws(r, nil)
			if len(raws) != got.rows[r].fields || body+end != got.raw(r) || strings.Join(raws, string(got.Dialect.Comma)) != body {
				t.Fatalf("%q: row %q is %q, %q, %q", text, got.raw(r), raws, body, end)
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
		out, _, err := Encode(rows, cols, value, got.Dialect, &Origin{File: got}, false)
		// Widening a file whose separator was a guess must be refused,
		// even if the new fields would read back as intended.
		if want.Dialect.guess != "" && cols > widest {
			if err == nil || !strings.Contains(err.Error(), "cannot add a column") || out != nil {
				t.Fatalf("%q widened from %d to %d fields: %q (%v)", text, widest, cols, out, err)
			}
			uncertain++
			continue
		}
		if err != nil {
			refused++
			continue
		}
		// It reads as the sheet to who knows nothing of it.
		back, err := Parse(out, name)
		if err != nil {
			t.Fatal(err)
		}
		if want.Dialect.guess != "" && back.most() > widest {
			t.Fatalf("round %d: %q gained a field: %q", i, text, out)
		}
		as := back.Workbook("a").Sheets[0]
		for r := 1; r <= rows; r++ {
			for c := 1; c <= cols; c++ {
				v, f, _ := value(r, c)
				x := as.Get(r, c)
				v.Text = strings.ReplaceAll(v.Text, "\r\n", "\n") // a line break, however it is written
				x.Text = strings.ReplaceAll(x.Text, "\r\n", "\n")
				v.Num, x.Num = v.Num+0, x.Num+0 // -0 is written 0
				if keyOf(&v) != keyOf(&x) && !(f.Kind != grid.General && v.Kind == grid.Number) {
					t.Fatalf("round %d, %q edited: %s holds %+v, and the file %q has %+v", i, text, grid.CellName(r, c), v, out, x)
				}
			}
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
