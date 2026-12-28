package sheets

import (
	"bytes"
	"fmt"
	"math/rand"
	"slices"
	"strconv"
	"strings"
	"testing"
	"unicode/utf16"

	"golang.org/x/text/encoding/charmap"
)

// A csvKind is a way to write a CSV file.
type csvKind struct {
	sep      string
	comma    bool   // decimal comma
	quotes   string // none, all, texts, or some: here and there
	encoding string
	crlf     string // lf, crlf, or both
	last     bool   // the last line ends with a break
}

// csvLine is a row as it stands in the file: its fields, quotes and all, and its
// line break.
type csvLine struct {
	fields []string
	end    string
}

func (k csvKind) bytes(lines []csvLine) []byte {
	var b strings.Builder
	for i, l := range lines {
		b.WriteString(strings.Join(l.fields, k.sep))
		switch {
		case i == len(lines)-1 && !k.last:
		case l.end == "":
			b.WriteString(k.newEnd(lines))
		default:
			b.WriteString(l.end)
		}
	}
	text := b.String()
	switch k.encoding {
	case "utf-8 with a mark":
		return []byte("\xef\xbb\xbf" + text)
	case "windows-1252":
		b, err := charmap.Windows1252.NewEncoder().Bytes([]byte(text))
		if err != nil {
			panic(err)
		}
		return b
	case "utf-16le", "utf-16be":
		var out []byte
		for _, u := range append([]uint16{0xFEFF}, utf16.Encode([]rune(text))...) {
			if k.encoding == "utf-16le" {
				out = append(out, byte(u), byte(u>>8))
			} else {
				out = append(out, byte(u>>8), byte(u))
			}
		}
		return out
	}
	return []byte(text)
}

// newEnd is the break of a line that had none.
func (k csvKind) newEnd([]csvLine) string {
	if k.crlf == "lf" {
		return "\n"
	}
	return "\r\n"
}

func (k csvKind) number(s string) string {
	if k.comma {
		return strings.ReplaceAll(s, ".", ",")
	}
	return s
}

// put is a value as the file would have it: must, it cannot do without quotes.
func (k csvKind) put(s string, text bool, rnd *rand.Rand) string {
	must := strings.ContainsAny(s, "\"\n"+k.sep)
	if must || s != "" && (k.quotes == "all" || k.quotes == "texts" && text || k.quotes == "some" && rnd.Intn(3) == 0) {
		return `"` + strings.ReplaceAll(s, `"`, `""`) + `"`
	}
	return s
}

func someKind(rnd *rand.Rand) csvKind {
	k := csvKind{
		sep:      []string{",", ";", "\t", "|"}[rnd.Intn(4)],
		quotes:   []string{"none", "all", "texts", "some"}[rnd.Intn(4)],
		encoding: []string{"utf-8", "utf-8 with a mark", "windows-1252", "utf-16le", "utf-16be"}[rnd.Intn(5)],
		crlf:     []string{"lf", "crlf", "both"}[rnd.Intn(3)],
		last:     rnd.Intn(3) > 0,
	}
	k.comma = k.sep == ";" && rnd.Intn(3) > 0
	return k
}

// made makes a file up of that kind. Its columns: a number of its own for each row,
// texts, numbers, and more; rows below hold alike values spelled in other ways.
func (k csvKind) made(rnd *rand.Rand) []csvLine {
	end := func(i int) string {
		if k.crlf == "both" && i > 0 && rnd.Intn(2) == 0 {
			return "\n"
		}
		return k.newEnd(nil)
	}
	texts := []string{"Köln", "Zoë", "a b", "say \"é\"", "two\nlines", "x" + k.sep + "é", "", "007", "e"}
	numbers := []string{"1.5", "1.50", "2.25", "3", "12.75", "-4.10", "1e3", "+5", "", "0.5"}
	lines := []csvLine{{[]string{k.put("Nr", true, rnd), k.put("Name", true, rnd), k.put("Price", true, rnd), k.put("Größe", true, rnd)}, end(0)}}
	n := 3 + rnd.Intn(12)
	for i, id := range rnd.Perm(n) {
		l := csvLine{end: end(i + 1)}
		l.fields = []string{
			k.put(strconv.Itoa(100+id), false, rnd),
			k.put(texts[rnd.Intn(len(texts))], true, rnd),
			k.put(k.number(numbers[rnd.Intn(len(numbers))]), false, rnd),
			k.put([]string{"S", "M", "L"}[rnd.Intn(3)], true, rnd),
		}
		if i == 0 { // what tells the decimal mark
			l.fields[2] = k.put(k.number("7.25"), false, rnd)
		}
		if rnd.Intn(4) == 0 {
			l.fields = append(l.fields, "") // a separator at the end of the line
		}
		lines = append(lines, l)
	}
	for range rnd.Intn(3) { // rows with nothing in them, as Excel leaves them
		lines = append(lines, csvLine{[]string{"", "", "", ""}, end(1)})
	}
	return lines
}

// TestCSVWrittenAsItWas makes files up of every kind (separator, decimal comma,
// quotes, encoding, line breaks, last line), and edits them: a cell typed into, rows
// put in, taken out and sorted. What comes back is the file with that changed in
// its text: every other byte is where it was. The text is changed here without
// anything of the package.
func TestCSVWrittenAsItWas(t *testing.T) {
	rounds := 3000
	if raceSlow > 1 {
		rounds = 150
	}
	kinds := map[csvKind]bool{}
	for seed := range rounds {
		rnd := rand.New(rand.NewSource(int64(seed)))
		k := someKind(rnd)
		kinds[k] = true
		lines := k.made(rnd)
		ended := func() { // a last line without a break has none to take elsewhere
			if !k.last {
				lines[len(lines)-1].end = ""
			}
		}
		ended()
		first := k.bytes(lines)
		book, err := Open("Costs.csv", first)
		if err != nil {
			t.Fatal(err)
		}
		held := 0 // rows with something in them, the header one of them
		for _, l := range lines {
			if l.fields[0] != "" {
				held++
			}
		}
		var did []string
		next := 500
		for range 1 + rnd.Intn(5) {
			var cmd Command
			switch op := rnd.Intn(6); {
			case op < 2: // a cell
				r, c := 1+rnd.Intn(held-1), rnd.Intn(4)
				value, text := "", c == 1 || c == 3
				switch c {
				case 0:
					next++
					value = strconv.Itoa(next)
				case 2:
					next++
					value = strconv.Itoa(next) + ".75"
				default:
					value = []string{"Ny ö", "a" + k.sep + "b", "Plain"}[rnd.Intn(3)]
				}
				if lines[r].fields[0] == "?" {
					continue // it is new as a whole
				}
				cmd = Cmd("set", string(rune('A'+c))+strconv.Itoa(r+1), value)
				l := &lines[r]
				l.fields = slices.Clone(l.fields)
				was := l.fields[c]
				l.fields[c] = k.put(k.number(value), text, rnd)
				if k.quotes == "some" && !strings.Contains(value, k.sep) {
					l.fields[c] = "?" // as its neighbours are, for the most part
				}
				if was == "" || k.quotes == "texts" && !text {
					l.fields[c] = "?" // nothing stood there to go by
				}
			case op == 2: // rows out
				if held < 4 {
					continue
				}
				r := 2 + rnd.Intn(held-2) // the row that tells the mark stays
				cmd = Cmd("rows", "delete", strconv.Itoa(r+1))
				lines = slices.Delete(slices.Clone(lines), r, r+1)
				held--
			case op == 3: // rows in, and values in them
				r := 2 + rnd.Intn(held-1)
				next++
				cmd = Cmd("rows", "insert", strconv.Itoa(r+1))
				if did = append(did, cmd.String()); true {
					c, err := book.Run(cmd)
					if err != nil {
						t.Fatal(err)
					}
					book = c.After
				}
				cmd = Cmd("set", "A"+strconv.Itoa(r+1), strconv.Itoa(next))
				lines = slices.Insert(slices.Clone(lines), r, csvLine{[]string{"?"}, ""})
				held++
			case op == 4: // sorted, by numbers that are all there
				down := rnd.Intn(2) == 0
				cmd = Cmd("sort", "Costs", map[bool]string{true: "Nr:desc", false: "Nr"}[down])
				lines = slices.Clone(lines)
				if slices.ContainsFunc(lines[1:held], func(l csvLine) bool { return l.fields[0] == "?" }) {
					continue
				}
				slices.SortStableFunc(lines[1:held], func(a, b csvLine) int {
					x, _ := strconv.Atoi(strings.Trim(a.fields[0], `"`))
					y, _ := strconv.Atoi(strings.Trim(b.fields[0], `"`))
					if down {
						return y - x
					}
					return x - y
				})
			default: // nothing at all
				as, _, err := book.As("Copy.csv")
				if err != nil {
					t.Fatal(err)
				}
				a, _ := as.Bytes()
				b, _ := book.Bytes()
				if !bytes.Equal(a, b) {
					t.Fatalf("seed %d, %+v: a copy of %q is %q", seed, k, b, a)
				}
				continue
			}
			did = append(did, cmd.String())
			c, err := book.Run(cmd)
			if err != nil {
				t.Fatalf("seed %d, %+v, %v: %v", seed, k, did, err)
			}
			book = c.After
			ended()
		}
		got, err := book.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		if at := unlike(k, got, lines); at != "" {
			t.Fatalf("seed %d, %+v, %v:\nthe file  %q\nbecomes   %q\nand not   %q\n%s", seed, k, did, first, got, k.bytes(lines), at)
		}
	}
	t.Logf("%d kinds of file", len(kinds))
}

// unlike compares a file with the one that was to come, where "?" is a field of
// which only the place is known.
func unlike(k csvKind, got []byte, lines []csvLine) string {
	const mark = "\x01"
	marked := make([]csvLine, len(lines))
	for i, l := range lines {
		l.fields = slices.Clone(l.fields)
		for c, f := range l.fields {
			if f == "?" {
				l.fields[c] = mark
			}
		}
		marked[i] = l
	}
	want := k.bytes(marked)
	unit := k.bytes([]csvLine{{[]string{mark}, "\n"}})
	switch k.encoding {
	case "utf-16le", "utf-16be":
		unit = unit[2:4]
	default:
		unit = []byte(mark)
	}
	pieces := bytes.Split(want, unit)
	rest := got
	for i, p := range pieces {
		n := 0
		if i > 0 {
			if n = bytes.Index(rest, p); n < 0 || len(p) == 0 && i == len(pieces)-1 {
				n = len(rest)
			}
			if i == len(pieces)-1 && bytes.HasSuffix(rest, p) {
				n = len(rest) - len(p)
			}
			if n > 60 {
				return fmt.Sprintf("a field of %d bytes: %q", n, rest[:n])
			}
		}
		if !bytes.HasPrefix(rest[n:], p) {
			return fmt.Sprintf("at %q, not %q", rest[n:], p)
		}
		rest = rest[n+len(p):]
	}
	if len(rest) > 0 {
		return fmt.Sprintf("%q is left over", rest)
	}
	return ""
}

// What a file is known to be stays known while a program holds it: the last number
// with a decimal comma goes, the last é of a file that is not UTF-8, the last
// separator.
func TestCSVWayIsHeld(t *testing.T) {
	w, err := Open("Kvar.csv", []byte("Namn;Pris\r\nK\xf6ln;1,5\r\n"))
	if err != nil {
		t.Fatal(err)
	}
	for _, cmd := range []Command{Cmd("set", "A2", "x"), Cmd("clear", "B2"), Cmd("cols", "delete", "A"), Cmd("cols", "insert", "A"), Cmd("set", "A1", "Ort", "A2", "Malmö", "B2", "2.75")} {
		c, err := w.Run(cmd)
		if err != nil {
			t.Fatal(err)
		}
		w = c.After
	}
	b, _ := w.Bytes()
	if got := string(b); got != "Ort;Pris\r\nMalm\xf6;2,75\r\n" {
		t.Errorf("%q", got)
	}
	if c := w.Cell(Place{"Kvar", 2, 2}); c.Number != 2.75 {
		t.Errorf("B2 is %+v", c)
	}
	// What the encoding has no letter for is refused, by name, and nothing changes.
	_, err = w.Run(Cmd("set", "A2", "売上"))
	if err == nil || !strings.Contains(err.Error(), "windows-1252 text, which cannot hold '売'") {
		t.Errorf("%v", err)
	}
}

// And so it is by whatever way a program makes the file: edited as it is, as another
// CSV file, or from a workbook made of it; and once more after that.
func TestCSVWayGoesAlong(t *testing.T) {
	run := func(w *Workbook, words ...string) *Workbook {
		t.Helper()
		c, err := w.Run(Cmd(words...))
		if err != nil {
			t.Fatal(err)
		}
		return c.After
	}
	as := func(w *Workbook, _ string, err error) *Workbook {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
		return w
	}
	for _, c := range []struct{ was, one, two, first, second string }{
		{"Namn;Pris\r\nK\xf6ln;1,5\r\n", "Malmö", "Växjö", "Namn;Pris\r\nMalm\xf6;2,75\r\n", "Namn;Pris\r\nMalm\xf6;2,75\r\nV\xe4xj\xf6;1,25\r\n"},
		{"Namn;Pris\nKöln;1,5", "Malmö", "Växjö", "Namn;Pris\nMalmö;2,75", "Namn;Pris\nMalmö;2,75\nVäxjö;1,25"},
		{"\xef\xbb\xbfNamn|Pris\r\nx|1.5\r\n", "Malmö", "Växjö", "\xef\xbb\xbfNamn|Pris\r\nMalmö|2.75\r\n", "\xef\xbb\xbfNamn|Pris\r\nMalmö|2.75\r\nVäxjö|1.25\r\n"},
	} {
		held, err := Open("K.csv", []byte(c.was))
		if err != nil {
			t.Fatal(err)
		}
		held = run(run(held, "set", "A2", "x"), "clear", "B2") // now the file does not tell
		for how, w := range map[string]func(cmd ...string) *Workbook{
			"edited as it is": func(cmd ...string) *Workbook { return run(held, cmd...) },
			"As":              func(cmd ...string) *Workbook { return run(as(held.As("K.csv")), cmd...) },
			"edited, then As": func(cmd ...string) *Workbook { return as(run(held, cmd...).As("Copy.csv")) },
			"AsLike":          func(cmd ...string) *Workbook { return as(run(as(held.As("K.xlsx")), cmd...).AsLike(held)) },
			"AsLike of a As": func(cmd ...string) *Workbook {
				return as(run(as(held.As("K.xlsx")), cmd...).AsLike(as(held.As("K.csv"))))
			},
		} {
			now := w("set", "A2", c.one, "B2", "2.75")
			sheet := now.Sheets()[0]
			if b, _ := now.Bytes(); string(b) != c.first || now.Cell(Place{sheet, 2, 1}).Text != c.one || now.Cell(Place{sheet, 2, 2}).Number != 2.75 {
				t.Errorf("%s: %q, read as %v and %v; not %q", how, b, now.Cell(Place{sheet, 2, 1}), now.Cell(Place{sheet, 2, 2}), c.first)
			}
			now = run(now, "set", "A3", c.two, "B3", "1.25")
			if b, _ := now.Bytes(); string(b) != c.second || now.Cell(Place{sheet, 3, 1}).Text != c.two {
				t.Errorf("%s, and edited: %q, not %q", how, b, c.second)
			}
		}
	}
}

// Bytes a file's encoding has no letter for stay as they are.
func TestCSVBytesWithoutLetter(t *testing.T) {
	const was = "a,b\n\x81\xe9\x9d,2\n1,2\n"
	w, err := Open("a.csv", []byte(was))
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Cmd("set", "B3", "5"), Cmd("set", "B2", "3"))
	if err != nil {
		t.Fatal(err)
	}
	if b, _ := c.After.Bytes(); string(b) != "a,b\n\x81\xe9\x9d,3\n1,5\n" {
		t.Errorf("%q", b)
	}
}

// Columns put in and taken out leave every other field as it stands.
func TestCSVColumns(t *testing.T) {
	for _, c := range []struct{ was, now, cmd string }{
		{"\"a\";b;c\r\n\"x\";1,50;\"\"\n;;\n", "\"a\";;b;c\r\n\"x\";;1,50;\"\"\n;;;\n", "cols insert B"},
		{"\"a\";b;c\r\n\"x\";1,50;\"\"\n;;\n", "\"a\";c\r\n\"x\";\"\"\n;\n", "cols delete B"},
		{"Report\n\na,b\n1.0,2\n", "Report\n\na,b,c\n1.0,2,\n", "set C3 c"},
		{"a,b,\n1.0,2,\n", "a,b,c\n1.0,2,\n", "set C1 c"},
	} {
		w, err := Open("a.csv", []byte(c.was))
		if err != nil {
			t.Fatal(err)
		}
		did, err := w.Run(Cmd(strings.Fields(c.cmd)...))
		if err != nil {
			t.Fatal(err)
		}
		if b, _ := did.After.Bytes(); string(b) != c.now {
			t.Errorf("%s: %q becomes %q, not %q", c.cmd, c.was, b, c.now)
		}
	}
}

// A workbook made of a CSV file goes back to it with only what changed, and that written
// as an edit of the file itself writes it.
func TestAsLike(t *testing.T) {
	const was = "\xef\xbb\xbf\"Nr\";\"Name\";\"Price\"\r\n1;\"b\";1,50\r\n1;\"b\";1,5\r\n2;\"c\";1.234,5\n;;\r\n"
	csv, err := Open("Costs.csv", []byte(was))
	if err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct{ now, script string }{
		{was, "set E1 x\nclear E1"},
		{was, "fmt"},
		{strings.Replace(was, "\n2;\"c\";1.234,5", "\n2;\"d\";2.469,0", 1), "set B4 d C4 =1234.5*2"},
		{strings.Replace(was, "1;\"b\";1,50\r\n", "1;\"b\";1,50\r\n7;\"new\";2,5\r\n", 1), "rows insert 3\nset A3 7 B3 new C3 2.5"},
		{strings.Replace(was, "2;\"c\";1.234,5\n", "", 1), "rows delete 4"},
	} {
		book, _, err := csv.As("Costs.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		cmds, err := Parse(c.script)
		if err != nil {
			t.Fatal(err)
		}
		did, err := book.Run(cmds...)
		if err != nil {
			t.Fatal(err)
		}
		as, _, err := did.After.AsLike(csv)
		if err != nil {
			t.Fatal(err)
		}
		if b, _ := as.Bytes(); string(b) != c.now {
			t.Errorf("%s: %q, not %q", c.script, b, c.now)
		}
	}
}

// What changed in a workbook made of a CSV file is written in the look its cell had there.
func TestAsLikeLooks(t *testing.T) {
	for _, was := range []string{
		"\"Nr\";\"Price\";\"Share\"\n1;1.249,00;4%\n2;900,00;4,5%\n3;80,50;12%\n",
		"Nr,Price,Share\n1,\"$1,249.00\",2026-03-01\n2,$900.00,2026-04-01\n3,$80.50,2026-05-01\n",
		"Nr,Price,Share\n1,\"1,249\",0.5\n2,900,0.25\n3,80,1.5\n",
	} {
		csv, err := Open("P.csv", []byte(was))
		if err != nil {
			t.Fatal(err)
		}
		book, _, err := csv.As("P.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		for _, cmd := range []Command{Cmd("set", "B3", "950"), Cmd("set", "B3", "1950.5"), Cmd("set", "B4", "=B2*2"), Cmd("set", "C3", "0.25"), Cmd("set", "A3", "7000"), Cmd("set", "A5", "4", "B5", "12.5")} {
			one, err := csv.Run(cmd)
			if err != nil {
				t.Fatal(err)
			}
			two, err := book.Run(cmd)
			if err != nil {
				t.Fatal(err)
			}
			back, _, err := two.After.AsLike(csv)
			if err != nil {
				t.Fatal(err)
			}
			a, _ := one.After.Bytes()
			b, _ := back.Bytes()
			if string(a) != string(b) {
				t.Errorf("%s\n in place %q\nand back %q", cmd, a, b)
			}
		}
	}
}

// A row that was changed is still itself where others were deleted, put in or changed
// beside it: --like writes what an edit in place writes.
func TestAsLikeAmongLostRows(t *testing.T) {
	const was = "Nr|Namn|Pris|Antal\n1|Malmo|1.5|12\n2|Koln|0.25|900.00\n3|\"Ystad\"|80.50|7\n4|Lund|1.50|80.50\n5|Umea|7|1249.00\n"
	csv, err := Open("P.csv", []byte(was))
	if err != nil {
		t.Fatal(err)
	}
	book, _, err := csv.As("P.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	for _, cmds := range [][]Command{
		{Cmd("set", "B3", "Lund"), Cmd("rows", "delete", "2")},
		{Cmd("rows", "delete", "2"), Cmd("set", "B2", "Lund")},
		{Cmd("set", "B3", "Lund"), Cmd("set", "B5", "Kiruna"), Cmd("rows", "delete", "4")},
		{Cmd("set", "B3", "Lund"), Cmd("set", "B4", "Lund"), Cmd("rows", "delete", "2")},
		{Cmd("set", "B3", "Lund"), Cmd("set", "B4", "Boden"), Cmd("set", "B6", "Lund"), Cmd("rows", "delete", "5"), Cmd("rows", "delete", "2")},
		{Cmd("rows", "insert", "3"), Cmd("set", "A3", "9", "B3", "Boden", "C3", "2.75", "D3", "4"), Cmd("set", "B4", "Lund")},
		{Cmd("set", "B2", "Lund", "B3", "Lund", "B4", "Lund", "B5", "Boden", "B6", "Lund")},
	} {
		one, two := csv, book
		for _, cmd := range cmds {
			a, err := one.Run(cmd)
			if err != nil {
				t.Fatal(err)
			}
			b, err := two.Run(cmd)
			if err != nil {
				t.Fatal(err)
			}
			one, two = a.After, b.After
		}
		back, _, err := two.AsLike(csv)
		if err != nil {
			t.Fatal(err)
		}
		a, _ := one.Bytes()
		b, _ := back.Bytes()
		if string(a) != string(b) {
			t.Errorf("%v\n in place %q\nand back %q", cmds, a, b)
		}
	}
}

// A program that opens a CSV gets the same warning and the same values
// as one that converts it. A second pipe added later is text too, even
// when the resulting file is opened without its history.
func TestCSVOneColumnHeld(t *testing.T) {
	const text = "Note\nplain\nleft|right\n"
	w, err := Open("Notes.csv", []byte(text))
	if err != nil {
		t.Fatal(err)
	}
	book, said, err := w.As("Notes.xlsx")
	if err != nil || !strings.Contains(said, "assumed one column") || book.Cell(Place{"Notes", 3, 1}).Text != "left|right" {
		t.Fatalf("conversion: %s (%v)", said, err)
	}
	c, err := w.Run(Cmd("set", "A2", "more|text"), Cmd("read", "--json"))
	if err != nil {
		t.Fatal(err)
	}
	if !strings.Contains(c.Said[0].Text, "assumed one column") || !strings.Contains(c.Said[1].Text, "left|right") {
		t.Fatalf("held: %+v", c.Said)
	}
	b, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	again, err := Open("Notes.csv", b)
	if err != nil {
		t.Fatal(err)
	}
	for _, x := range []*Workbook{c.After, again} {
		if x.Cell(Place{"Notes", 2, 1}).Text != "more|text" || x.Cell(Place{"Notes", 3, 1}).Text != "left|right" {
			t.Fatalf("a note was split in %q", b)
		}
		// Editing one value did not settle what the unquoted pipe means.
		if _, err := x.Run(Cmd("set", "B1", "Date")); err == nil || !strings.Contains(err.Error(), "assumed one column") {
			t.Fatalf("added a column after editing %q: %v", b, err)
		}
	}
}
