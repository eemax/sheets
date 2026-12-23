package filter

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func texts(vs ...string) (out []Cell) {
	for _, v := range vs {
		c := Cell{Kind: grid.Text, Text: v, Shown: v}
		if v == "" {
			c = Cell{}
		}
		out = append(out, c)
	}
	return out
}

func numbersOf(vs ...float64) (out []Cell) {
	for _, v := range vs {
		out = append(out, Cell{Kind: grid.Number, Num: v, Shown: grid.ShowNumber(v)})
	}
	return out
}

// shows builds a condition over cells, and gives a letter for each that shows.
func shows(t *testing.T, cond string, cells []Cell) string {
	t.Helper()
	c, _, err := Build(0, cond, cells, false)
	if err != nil {
		return "! " + err.Error()
	}
	// As it is written and read again, and as its words are read again.
	f := Filter{Ref: grid.Range{R1: 1, C1: 1, R2: len(cells) + 1, C2: 1}, Columns: []Column{c}}
	in, err := c.Shows(cells)
	if err != nil {
		return "! " + err.Error()
	}
	back, err := Parse(`<autoFilter ref="` + f.Ref.String() + `">` + f.XML() + `</autoFilter>`)
	if err != nil {
		t.Fatal(err)
	}
	again, err := back.Columns[0].Shows(cells)
	if err != nil {
		t.Fatal(err)
	}
	said, _, err := Build(0, c.Words(false, false), cells, false)
	if err != nil {
		t.Errorf("%s says itself %q, which is not read: %v", cond, c.Words(false, false), err)
	}
	third, _ := said.Shows(cells)
	var out strings.Builder
	for i, yes := range in {
		if yes {
			out.WriteByte("abcdefghijklmnop"[i])
		}
		if again[i] != yes || err == nil && third[i] != yes {
			t.Errorf("%s: cell %d shows %v, written and read %v, said and read %v", cond, i, yes, again[i], third[i])
		}
	}
	return out.String()
}

func TestConditions(t *testing.T) {
	words := texts("Open", "closed", "", "Open late", "a*b", "axb", "10", `say "x"`, "Salt and pepper")
	nums := numbersOf(5, 10, 10, 20, -3)
	for _, c := range []struct {
		cond  string
		cells []Cell
		want  string
	}{
		{"= open", words, "a"}, {"<> open", words, "bcdefghi"}, {"in Open, closed, blank", words, "abc"},
		{"contains open", words, "ad"}, {"not contains open", words, "bcefghi"}, {"begins with OPEN", words, "ad"}, {"ends with late", words, "d"},
		{"contains *", words, "e"}, {"= a*b", words, "ef"}, {`= "a*b"`, words, "e"}, {`= "say ""x"""`, words, "h"},
		{"= Salt and pepper", words, "i"}, {"blank", words, "c"}, {"not blank", words, "abdefghi"},
		{"= open or = closed", words, "ab"}, {"begins with o and ends with e", words, "d"},
		{"> 5", nums, "bcd"}, {">= 10 and < 20", nums, "bc"}, {"< 0 or > 10", nums, "de"}, {"between 5 and 10", nums, "abc"},
		{"= 10", nums, "bc"}, {"<> 10", nums, "ade"}, {"top 1", nums, "d"}, {"top 2", nums, "bcd"}, {"bottom 1", nums, "e"}, {"top 1%", nums, "d"},
		{"above average", nums, "bcd"}, {"below average", nums, "ae"},
	} {
		if got := shows(t, c.cond, c.cells); got != c.want {
			t.Errorf("%s shows %s, want %s", c.cond, got, c.want)
		}
	}
	for cond, why := range map[string]string{
		"": "no condition", "about 5": "cannot read", "= Nope": "no cell of the column shows Nope", "top 0": "1 to 500", "top 101%": "1 to 100",
		"> 1 and < 9 and <> 4": "two tests", "> apple": "compares with a text", "> 3/1/2026": "2026-03-31", ">": "compared with nothing",
	} {
		if got := shows(t, cond, nums); !strings.Contains(got, why) || got[0] != '!' {
			t.Errorf("%q: %s, want %q", cond, got, why)
		}
	}
}

func TestSplit(t *testing.T) {
	labels := []string{"Net", "Net sales", "Q1 / Units", "", "a = b"}
	for in, want := range map[string]string{
		"Net > 5": "0:> 5", "net sales>5": "1:>5", "Q1 / Units top 3": "2:top 3", "E = x": "3:= x", "[a = b] = 5": "4:= 5", "Net": "0:",
	} {
		col, cond, err := Split(in, labels, 2)
		if got := string(rune('0'+col)) + ":" + cond; err != nil || got != want {
			t.Errorf("%q: %s %v, want %s", in, got, err, want)
		}
	}
	if _, _, err := Split("Nets > 5", labels, 2); err == nil {
		t.Error("a word that only begins with a header is taken for it")
	}
}
