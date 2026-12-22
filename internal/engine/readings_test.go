package engine

import (
	"fmt"
	"testing"
)

// codeBook holds a column of codes kept as text (A) and one of criteria (B).
type codeBook struct{ a, b []string }

func (b *codeBook) Cell(_ string, row, col int) (Value, string) {
	s := b.a
	if col == 2 {
		s = b.b
	}
	if row > len(s) || col > 2 {
		return Value{}, ""
	}
	return str(s[row-1]), ""
}
func (b *codeBook) Extent(string) (int, int, bool)     { return len(b.a), 2, true }
func (b *codeBook) Name(string, string) (string, bool) { return "", false }
func (b *codeBook) ArrayAt(string, int, int) (int, int, Area, bool) {
	return 0, 0, Area{}, false
}

// Counting 1,000 codes among 100,000, all of them text that some language
// reads as a number or a date.
func BenchmarkCountCodes(b *testing.B) {
	for _, form := range []string{"%d.%d", "%d.%d.1", "Item %d %d"} {
		b.Run(form, func(b *testing.B) {
			book := &codeBook{}
			for i := 0; i < 100000; i++ {
				book.a = append(book.a, fmt.Sprintf(form, i/300+1, i%300+1))
			}
			for i := 0; i < 1000; i++ {
				book.b = append(book.b, book.a[i*97])
			}
			for b.Loop() {
				e := New(book)
				for i := 0; i < 1000; i++ {
					e.Eval("S", 1, 9, fmt.Sprintf("COUNTIF(A1:A100000,B%d)", i+1))
				}
			}
		})
	}
}

// What a criterion makes of texts that look like numbers: known where every
// language of Excel says the same, though one reads "2.3" as a number,
// another as 2 March, a third as text. Excel (en-US) gives the known ones too.
func TestCriteriaReadings(t *testing.T) {
	const yes, no, unknown = "1", "0", "unknown"
	for _, c := range []struct{ cell, crit, want string }{
		// The same text, case aside, is the same in each.
		{"2.3", "2.3", yes}, {"2.3", "=2.3", yes}, {"1.10", "1.10", yes}, {"1.2.3", "1.2.3", yes}, {"13.2", "13.2", yes},
		{"1,200", "1,200", yes}, {"$5.00", "$5.00", yes}, {"2-Jan-2024", "2-JAN-2024", yes}, {"1/2/2024", "1/2/2024", yes},
		// Two that no language reads alike.
		{"1.10", "2.3", no}, {"2.4", "2.3", no}, {"3.2", "2.3", no}, {"2.31", "2.3", no}, {"1.100", "2.3", no}, {"abc", "2.3", no},
		{"1.2.4", "1.2.3", no}, {"2.1.3", "1.2.3", no}, {"1.2", "2.1.3", no}, {"5.13", "13.2", no}, {"", "2.3", no},
		{"1/3/2024", "1/2/2024", no}, {"Header", "1/2/2024", no}, {"A1.2", "1.2.3", no}, {"1-10", "2-3", no}, {"10%", "2.3", no},
		{"13:30", "2.3", no}, {"$5.00", "$5.10", no}, {"2024-01-03", "1/2/2024", no}, {"7", "2.3", no}, {"1,5", "1.5", no}, {"2.3", "7", no},
		// Alike in one, apart in another.
		{"2.30", "2.3", unknown}, {"2.300", "2.3", unknown}, {"2.03", "2.3", unknown}, {" 2.3", "2.3", unknown}, {"1.0", "1", unknown},
		{"1.200", "1200", unknown}, {"1,200", "1200", unknown}, {"2/3", "2.3", unknown}, {"3 Feb", "2/3", unknown},
		{"1/2/2024", "2024-01-02", unknown}, {"1/2/2024", "2024-02-01", unknown}, {"1/2/2024", "1.2.24", unknown},
		{"2. März", "2/3", unknown}, {"$5.00", "5", unknown}, {"5.0%", "5%", unknown}, {"(1.0)", "-1", unknown},
		// 2 March of the year Excel's clock shows, or a year written.
		{"2.3", "2.3.2024", unknown}, {"2.3", "2.3.1999", no}, {"45353", "2/3", unknown},
		{"1.1", "1.13", unknown}, {"1.1", "1.50", no}, {"1.1", "1.12", no},
		// Read alike in every language.
		{"2", "2", yes}, {"02", "2", yes}, {" 8 ", "8", yes}, {"1e3", "1000", yes}, {"2024-01-02", "45293", yes}, {"3", "2", no},
		// A number differs from any text; a language that reads both as text
		// finds the same text no different.
		{"2.4", "<>2.3", yes}, {"2.30", "<>2.3", yes}, {"2.3", "<>2.3", unknown}, {"2", "<>2", yes}, {"2.3", "<>2", yes}, {"abc", "<>2.3", yes},
		// Text is in no order with a number.
		{"2.3", ">2", no}, {"2.3", "<=7", no}, {"2.3", ">1/2/2024", unknown},
	} {
		e := New(newBook(map[string]any{"A1": c.cell}))
		if got := criterionShown(e, `COUNTIF(A1,"`+c.crit+`")`); got != c.want {
			t.Errorf("COUNTIF of %q with %q: got %s, want %s", c.cell, c.crit, got, c.want)
		}
	}
}

func criterionShown(e *Engine, f string) string {
	v := e.Eval("Sheet1", 1, 9, f)
	if unknownValue(v) {
		return "unknown"
	}
	return show(v)
}

// Codes kept as text beside a number: the number 2.3 equals the code "2.3"
// in English alone, and text "2.3" the number 2.3.
func TestCriteriaCodes(t *testing.T) {
	cells := map[string]any{"A2": "2.3", "A3": "2.4", "A4": "1.10", "B2": 5, "B3": 7, "B4": 1, "B5": 4,
		"C2": 2, "D2": 45293}
	texts := New(newBook(cells))
	cells["A5"] = 2.3
	mixed := New(newBook(cells))
	for _, c := range []struct{ formula, texts, mixed string }{
		{`SUMIF(A2:A5,"2.3",B2:B5)`, "5", "unknown"}, // Excel (en-US), mixed: 9
		{`COUNTIF(A2:A5,"2.3")`, "1", "unknown"},
		{`COUNTIF(A2:A5,A2)`, "1", "unknown"},
		{`SUMIFS(B2:B5,A2:A5,"2.4")`, "7", "7"},
		{`SUMIFS(B2:B5,A2:A5,A4)`, "1", "1"},
		{`SUMIF(A2:A5,2.3,B2:B5)`, "unknown", "unknown"},
		{`SUMIF(A2:A5,2.5,B2:B5)`, "0", "0"},
		{`COUNTIF(A2:A5,">2")`, "0", "1"},
		{`SUMIFS(B2:B5,A2:A5,"<>2")`, "17", "17"},
		{`SUMIFS(B2:B4,A2:A4,"<>2.5")`, "13", "13"},
		{`SUMIFS(B2:B5,A2:A5,"<>2.3")`, "unknown", "unknown"}, // Excel (en-US), mixed: 13
		{`COUNTIF(A5,"2.3")`, "0", "1"},                       // nothing asks for the language
		// Each criterion is asked for itself.
		{`COUNTIFS(B2:B5,"4.0",A2:A5,"<>7")`, "1", "1"},
		{`COUNTIFS(C2:C5,"2.0",D2:D5,"2/1/2024")`, "unknown", "unknown"},
		{`MATCH("2.3",A2:A5,0)`, "1", "1"},
		{`XLOOKUP("1.10",A2:A5,B2:B5)`, "1", "1"},
		{`SUMPRODUCT((A2:A5="2.3")*B2:B5)`, "5", "5"},
	} {
		if got := criterionShown(texts, c.formula); got != c.texts {
			t.Errorf("=%s over texts: got %s, want %s", c.formula, got, c.texts)
		}
		if got := criterionShown(mixed, c.formula); got != c.mixed {
			t.Errorf("=%s beside a number: got %s, want %s", c.formula, got, c.mixed)
		}
	}
}

// Every pair of two-part codes held against a German Excel and an English
// one, written out here on their own: what is said to match nowhere matches
// in neither, whatever year the clock shows.
func TestReadingsAgainstLanguages(t *testing.T) {
	german := func(s string, now int) float64 {
		var a, b int
		fmt.Sscanf(s, "%d.%d", &a, &b)
		if n, ok := civilSerial(now, b, a); ok {
			return n
		}
		if n, ok := civilSerial(fullYear(b, 2), a, 1); ok {
			return n
		}
		return -1
	}
	e := New(newBook(nil))
	var codes []string
	for a := 1; a <= 32; a += 1 + a/13*6 {
		for b := 0; b <= 32; b++ {
			codes = append(codes, fmt.Sprintf("%d.%d", a, b))
		}
	}
	for _, now := range []int{2007, 2026} {
		for _, p := range codes {
			for _, q := range codes {
				if e.readText(p).meets(e.readText(q), false) {
					continue
				}
				en1, _ := textNumberOf(p, false)
				en2, _ := textNumberOf(q, false)
				if de := german(p, now); en1 == en2 || de >= 0 && de == german(q, now) {
					t.Fatalf("%s and %s are said to be equal in no language", p, q)
				}
			}
		}
	}
}
