package delim

import (
	"math"
	"math/rand"
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"golang.org/x/text/encoding/charmap"
	"golang.org/x/text/encoding/unicode"
)

// encodeSame writes a file back from its own workbook, as an edit that
// changed nothing does.
func encodeSame(t *testing.T, f *File, change func(s *grid.Sheet)) string {
	t.Helper()
	wb := f.Workbook("S")
	s := wb.Sheets[0]
	if change != nil {
		change(s)
	}
	u := s.Used()
	rows, cols := 0, 0
	if !u.Empty() {
		rows, cols = u.R2, u.C2
	}
	out, _, err := Encode(rows, cols, func(r, c int) (grid.Cell, grid.Format, error) {
		x := s.Get(r, c)
		return x, wb.FormatOf(&x), nil
	}, f.Dialect, &Origin{File: f}, false)
	if err != nil {
		t.Fatal(err)
	}
	return string(out)
}

func TestRoundTripUnchanged(t *testing.T) {
	for name, text := range map[string]string{
		"crlf, quotes":       "a,b,c\r\n\"x, y\",\"say \"\"hi\"\"\",3\r\n",
		"no final newline":   "a,b\n1,2",
		"blank lines":        "a,b\n\n1,2\n\n\n",
		"ragged":             "a,b,c\n1\n1,2,3,4\n",
		"semicolons":         "a;b\n1,5;2\n",
		"multiline field":    "a,b\n\"one\ntwo\",2\n",
		"numbers as written": "n,m\n1.50,\"1,200\"\n$5,12%\n007,2026-03-01\n",
		"tabs":               "a\tb\n1\t2\n",
		"empty":              "",
	} {
		f, err := Parse([]byte(text), "x.csv")
		if err != nil {
			t.Fatalf("%s: %v", name, err)
		}
		if got := encodeSame(t, f, nil); got != text {
			t.Errorf("%s: wrote %q, want %q", name, got, text)
		}
	}
}

func TestEditKeepsTheRest(t *testing.T) {
	text := "Item,Amount,Code\r\nPen,\"1,200\",007\r\nInk,$5.50,008\r\n"
	f, err := Parse([]byte(text), "x.csv")
	if err != nil {
		t.Fatal(err)
	}
	got := encodeSame(t, f, func(s *grid.Sheet) {
		c := s.Get(3, 2)
		c.Num = 6.25
		s.Set(3, 2, c)
		s.Set(4, 1, grid.Cell{Kind: grid.Text, Text: "Pad"})
	})
	want := "Item,Amount,Code\r\nPen,\"1,200\",007\r\nInk,$6.25,008\r\nPad,,\r\n"
	if got != want {
		t.Errorf("got %q, want %q", got, want)
	}
}

func TestSniff(t *testing.T) {
	for text, want := range map[string]rune{
		"a,b,c\n1,2,3\n":         ',',
		"a;b;c\n1,5;2;3\n":       ';',
		"a\tb\n1\t2\n":           '\t',
		"a|b|c\n1|2|3\n":         '|',
		"\"x;y\",b\n\"1;2\",3\n": ',',
		"single\nvalues\n":       ',',
	} {
		if got, _ := sniff(text, false); got != want {
			t.Errorf("sniff(%q) = %q, want %q", text, got, want)
		}
	}
	if got, _ := sniff("a,b\n", true); got != '\t' {
		t.Errorf(".tsv sniffed %q", got)
	}
}

func TestDecimalComma(t *testing.T) {
	f, err := Parse([]byte("Name;Amount;Rate;Big\nA;1.234,50;3,5%;1.234\nB;12,00;10%;2.000\n"), "eu.csv")
	if err != nil {
		t.Fatal(err)
	}
	if !f.Dialect.DecimalComma {
		t.Fatal("decimal comma not recognised")
	}
	wb := f.Workbook("S")
	s := wb.Sheets[0]
	for _, tt := range []struct {
		r, c int
		want float64
	}{{2, 2, 1234.5}, {2, 3, 0.035}, {2, 4, 1234}, {3, 2, 12}, {3, 4, 2000}} {
		if got := s.Get(tt.r, tt.c); got.Kind != grid.Number || got.Num != tt.want {
			t.Errorf("%s = %+v, want %v", grid.CellName(tt.r, tt.c), got, tt.want)
		}
	}
	// 1,234 alone could be either; with decimal points elsewhere it is not
	// a decimal comma.
	f, _ = Parse([]byte("a;b\n1,234;2.5\n"), "x.csv")
	if f.Dialect.DecimalComma {
		t.Error("decimal comma read into 1,234 next to 2.5")
	}
	// Written back with the file's marks.
	got := Text(grid.Cell{Kind: grid.Number, Num: 2.5}, grid.Format{}, Dialect{DecimalComma: true}, false)
	if got != "2,5" {
		t.Errorf("2.5 written as %q", got)
	}
}

func TestEncodings(t *testing.T) {
	cp, _ := charmap.Windows1252.NewEncoder().String("Name,City\nZoë,Köln\n")
	f, err := Parse([]byte(cp), "w.csv")
	if err != nil {
		t.Fatal(err)
	}
	if f.Dialect.Encoding != "windows-1252" || f.Row(1)[1] != "Köln" {
		t.Errorf("windows-1252: %+v %q", f.Dialect, f.text)
	}
	if got := encodeSame(t, f, nil); got != cp {
		t.Errorf("windows-1252 written back as %q", got)
	}
	u16, _ := unicode.UTF16(unicode.LittleEndian, unicode.UseBOM).NewEncoder().String("a\tb\r\n1\t2\r\n")
	f, err = Parse([]byte(u16), "u.csv")
	if err != nil {
		t.Fatal(err)
	}
	if f.Dialect.Encoding != "utf-16le" || f.Dialect.Comma != '\t' || f.Row(1)[0] != "1" {
		t.Errorf("utf-16: %+v %q", f.Dialect, f.text)
	}
	if got := encodeSame(t, f, nil); got != u16 {
		t.Errorf("utf-16 written back differently")
	}
	f, _ = Parse([]byte("\xef\xbb\xbfa,b\n1,2\n"), "b.csv")
	if !f.Dialect.BOM || f.Row(0)[0] != "a" {
		t.Errorf("BOM: %+v %q", f.Dialect, f.text)
	}
	if got := encodeSame(t, f, nil); got != "\xef\xbb\xbfa,b\n1,2\n" {
		t.Errorf("BOM written back as %q", got)
	}
}

func TestValues(t *testing.T) {
	d := DefaultDialect("x.csv")
	for field, want := range map[string]string{
		"1,200":      "number 1200",
		"00123":      "text 00123",
		"=SUM(A1)":   "text =SUM(A1)",
		"2026-03-01": "number 46082",
		"12%":        "number 0.12",
		"TRUE":       "bool",
		" hi ":       "text  hi ",
	} {
		v := d.Value(field)
		got := v.Kind.String()
		switch v.Kind {
		case grid.Number:
			got += " " + grid.FormatNumber(v.Num)
		case grid.Text:
			got += " " + v.Text
		}
		if got != want {
			t.Errorf("Value(%q) = %s, want %s", field, got, want)
		}
	}
}

func TestText(t *testing.T) {
	d := DefaultDialect("x.csv")
	for _, tt := range []struct {
		v    float64
		f    grid.Format
		want string
	}{
		{1200, grid.Format{Kind: grid.Integer}, "1,200"},
		{-1234.5, grid.Format{Kind: grid.Decimal, Decimals: 2}, "-1,234.50"},
		{5.5, grid.Format{Kind: grid.Currency, Decimals: 2, Symbol: "$"}, "$5.50"},
		{-5.5, grid.Format{Kind: grid.Currency, Decimals: 2, Symbol: "£"}, "-£5.50"},
		{7, grid.Format{Kind: grid.Currency, Symbol: "kr"}, "7 kr"},
		{0.125, grid.Format{Kind: grid.Percent, Decimals: 1}, "12.5%"},
		{0.07, grid.Format{Kind: grid.Percent}, "7%"},
		{0.072, grid.Format{Kind: grid.Percent}, "7.2%"},
		{-0.00072, grid.Format{Kind: grid.Percent}, "-0.072%"},
		{12, grid.Format{Kind: grid.Percent}, "1200%"},
		{0.8474337369372327, grid.Format{Kind: grid.Percent}, "84.74337369372327%"},
		{0.8474337369372327, grid.Format{}, "0.8474337369372327"},
		{46082, grid.Format{Kind: grid.Date}, "2026-03-01"},
		{0.5, grid.Format{}, "0.5"},
	} {
		got := Text(grid.Cell{Kind: grid.Number, Num: tt.v}, tt.f, d, false)
		if got != tt.want {
			t.Errorf("Text(%v, %+v) = %q, want %q", tt.v, tt.f, got, tt.want)
		}
		// What sheets writes, sheets reads back to the same value.
		if v := d.Value(got); v.Num != tt.v {
			t.Errorf("%q reads back as %v, want %v", got, v.Num, tt.v)
		}
	}
	plain := Dialect{Plain: true}
	if got := Text(grid.Cell{Kind: grid.Number, Num: 1200}, grid.Format{Kind: grid.Currency, Symbol: "$"}, plain, false); got != "1200" {
		t.Errorf("plain currency = %q", got)
	}
}

// A percentage is written with the digits of its number, and reads back as it.
func TestPercentReadsBack(t *testing.T) {
	t.Parallel()
	r := rand.New(rand.NewSource(1))
	d := DefaultDialect("x.csv")
	for i := range 200_000 {
		v := float64(i) / 10_000
		if i%2 == 1 {
			v = (r.Float64() - 0.5) * math.Pow(10, float64(r.Intn(60)-30))
		}
		got := Text(grid.Cell{Kind: grid.Number, Num: v}, grid.Format{Kind: grid.Percent}, d, false)
		if back := d.Value(got); back.Kind != grid.Number || back.Num != v {
			t.Fatalf("%v is written %s, and reads back as %v", v, got, back.Num)
		}
		if i%2 == 0 && len(got) > len("19.9999%") {
			t.Fatalf("%v is written %s", v, got)
		}
	}
}

func TestSheetName(t *testing.T) {
	for path, want := range map[string]string{
		"/x/sales.csv": "sales",
		"q1:2026.csv":  "q1_2026",
		"a-very-long-file-name-that-goes-on-and-on.csv": "a-very-long-file-name-that-goes",
		".csv": "Sheet1",
	} {
		if got := SheetName(path); got != want {
			t.Errorf("SheetName(%q) = %q, want %q", path, got, want)
		}
	}
}

// In a file with decimal commas, only numbers read with their marks
// swapped; a version or a dotted date stays as written.
func TestDecimalCommaOnlyNumbers(t *testing.T) {
	d := Dialect{Comma: ';', DecimalComma: true}
	for field, want := range map[string]string{"3.5.1": "t3.5.1", "2026.03.01": "t2026.03.01", "1.234,5": "n1234.5", "7,5": "n7.5", "1.234": "n1234"} {
		v := d.Value(field)
		if got := plainKey(grid.Cell{Kind: v.Kind, Text: v.Text, Num: v.Num}); got != want {
			t.Errorf("%s reads as %s, want %s", field, got, want)
		}
	}
}

// A Windows-1252 file says which character it cannot hold.
func TestEncodeUnrepresentable(t *testing.T) {
	d := Dialect{Comma: ',', Encoding: "windows-1252", FinalNewline: true}
	_, _, err := Encode(1, 1, func(int, int) (grid.Cell, grid.Format, error) {
		return grid.Cell{Kind: grid.Text, Text: "a → b"}, grid.Format{}, nil
	}, d, nil, false)
	if err == nil || !strings.Contains(err.Error(), `'→'`) {
		t.Errorf("err = %v", err)
	}
}

// A column of decimal commas added to a semicolon file must not turn it
// into a comma file: the header has no commas.
func TestSniffAddedDecimalColumn(t *testing.T) {
	text := "A;B;C\r\n" + strings.Repeat("x;4,03;y;4,23\r\n", 9)
	if c, _ := sniff(text, false); c != ';' {
		t.Errorf("sniffed %q", c)
	}
}

// A file read some rows at a time is the workbook it is read as in one go, its
// formats numbered alike.
func TestWorkbookInParts(t *testing.T) {
	was := rowsAtOnce
	defer func() { rowsAtOnce = was }()
	rnd := rand.New(rand.NewSource(11))
	fields := []string{"", "a", "12", "1,200", "12%", "$5.50", "2026-03-01", "2026-03-01 10:20", "TRUE", "1.25", "=A1", "'x"}
	for range 300 {
		var b strings.Builder
		for range rnd.Intn(40) {
			for c := range rnd.Intn(5) {
				if c > 0 {
					b.WriteByte(';')
				}
				b.WriteString(fields[rnd.Intn(len(fields))])
			}
			b.WriteByte('\n')
		}
		f, err := Parse([]byte(b.String()), "a.csv")
		if err != nil {
			t.Fatal(err)
		}
		for _, decimals := range []bool{false, true} {
			rowsAtOnce = 1 << 20
			whole := f.workbook("a", decimals)
			rowsAtOnce = 1 + rnd.Intn(9)
			if got := f.workbook("a", decimals); !reflect.DeepEqual(got, whole) {
				t.Fatalf("%q, %d rows at a time:\n%+v\nnot\n%+v", b.String(), rowsAtOnce, got, whole)
			}
		}
	}
}

// A byte that is no UTF-8 does not make the rest of a file another encoding.
func TestOneBadByte(t *testing.T) {
	for data, enc := range map[string]string{
		"a,b\n1,\xff\n2,\xc3\xa9\n":               "utf-8",
		"a,b\n1,\xff\n2,\xc3\xa9\xe2\x82\xac\n":   "utf-8",
		"a,b\n1,\xe9\n2,x\n":                      "windows-1252",
		"a,b\n1,\xbbSpa\xdf\xab\n2,x\n":           "windows-1252", // »Spaß«, ß« being one letter of UTF-8
		"a,b\n1,\xe5\xe4\xf6\n2,\xc3\xa9 or so\n": "windows-1252",
	} {
		if _, got, _, err := decode([]byte(data), nil); err != nil || got != enc {
			t.Errorf("%q is %s, not %s (%v)", data, got, enc, err)
		}
	}
}

// A lone mark below a heading can be text. Marks inside a quoted value
// do not count, however many lines it runs to.
func TestSeparatorEvidence(t *testing.T) {
	for _, sep := range []string{";", "|", "\t"} {
		for _, text := range []string{
			"Note\nplain\nleft:right\n",
			"Note\n\"left:middle:right\"\nleft:right\n",
			"\rNote\r\"a:b\"\rleft:right",
			"\r\nNote\r\n\"a:b\r\nc:d\"\r\nleft:right\r\n",
			strings.Repeat("plain\n", 20) + "left:right\n",
		} {
			text = strings.ReplaceAll(text, ":", sep)
			f, err := Parse([]byte(text), "notes.csv")
			if err != nil {
				t.Fatal(err)
			}
			if f.Cols() != 1 || !strings.Contains(f.Row(f.Len() - 1)[0], sep) || !strings.Contains(strings.Join(f.Told(), " "), "assumed one column") {
				t.Errorf("%q read as %q: %v", text, f.Row(f.Len()-1), f.Told())
			}
			if got := encodeSame(t, f, nil); got != text {
				t.Errorf("%q became %q", text, got)
			}
		}
	}
	for _, tt := range []struct {
		text string
		sep  rune
		warn bool
	}{
		{"Note\n\"a;b\nc;d\"\nplain\n", ',', false},
		{"Name;Cost\nA;1,5\nB;2,5\n", ';', false},
		{"a;\"a,b\"\nc;\"c,d\"\n", ';', false},
		{"a;\"a,b\"\nc;\"c,d\";extra\n", ';', false},
		{"Title\nx;y\na|b|c\nd|e\n", '|', true},
		{"Item|Cost\nPen\nBag|8|blue\n", '|', false},
		{"Item|Cost\nPen\nBag\n", '|', true},
		{"Item|Cost\n", '|', true},
		{"Item\nPen,red\nBag\n", ',', true},
		{"Title\nA;B;C\n", ';', true},
		{"Title\nA;B;C\nx;y;z\n", ';', false},
		{"Title\nA;B;C,D\n", ';', true},
		{"Title\nA;B;C\nx;y\n", ';', true},
		{"Title\nA;\"b\nc\"\n", ';', true},
		{"Title\nA|B\n" + strings.Repeat("x\n", 12) + "C|D|E\n", '|', true},
		{"A,B;C\nx,y;z\n", ',', true},
	} {
		f, err := Parse([]byte(tt.text), "data.csv")
		if err != nil {
			t.Fatal(err)
		}
		if f.Dialect.Comma != tt.sep || (len(f.Told()) > 0) != tt.warn {
			t.Errorf("%q: got %q, %v; want %q, warning %t", tt.text, f.Dialect.Comma, f.Told(), tt.sep, tt.warn)
		}
	}
	for _, name := range []string{"notes.tsv", "notes.csv"} {
		var known *Dialect
		if name == "notes.csv" {
			known = &Dialect{Comma: '\t', Encoding: "utf-8"}
		}
		f, err := ParseAs([]byte("Title\na\tb\n"), name, known)
		if err != nil || f.Cols() != 2 || len(f.Told()) != 0 {
			t.Errorf("known separator of %s: %+v, %v", name, f, err)
		}
	}
}

// A title with just a header below it has no second row of data to
// confirm the separator. A first row of data must use the header's.
func TestFirstRowBelowTitle(t *testing.T) {
	for _, sep := range []string{",", ";", "|", "\t"} {
		for _, title := range []string{"Report\r\n", strings.Repeat("Note\r\n", 15)} {
			text := title + strings.Join([]string{"Item", "Qty", "Colour"}, sep) + "\r\n"
			f, err := Parse([]byte(text), "items.csv")
			if err != nil {
				t.Fatal(err)
			}
			if f.Cols() != 3 || string(f.Dialect.Comma) != sep || len(f.Told()) == 0 {
				t.Errorf("%q: got %d columns with %q: %v", text, f.Cols(), f.Dialect.Comma, f.Told())
				continue
			}
			row := []string{"Mug", "Two", "Blue"}
			got := encodeSame(t, f, func(s *grid.Sheet) {
				for c, v := range row {
					s.Set(f.Len()+1, c+1, grid.Cell{Kind: grid.Text, Text: v})
				}
			})
			if want := text + strings.Join(row, sep) + "\r\n"; got != want {
				t.Errorf("got %q, want %q", got, want)
			}
		}
	}
}
