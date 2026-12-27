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
		{"= open or = closed", words, "ab"}, {"blank or = closed", words, "bc"}, {"not blank and <> open", words, "bdefghi"}, {"begins with o and ends with e", words, "d"},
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
		"> 1 and < 9 and <> 4": "two tests", "> apple": "compares with a text", "> 3/1/2026": "2026-03-31", ">": "needs a value to compare with",
	} {
		if got := shows(t, cond, nums); !strings.Contains(got, why) || got[0] != '!' {
			t.Errorf("%q: %s, want %q", cond, got, why)
		}
	}
}

// The word blank is the empty cells whatever the others hold, and in quotes that text.
func TestTextBlank(t *testing.T) {
	cells := texts("Open", "blank", "", "Blank", "x")
	for cond, want := range map[string]string{
		"blank": "c", "= blank": "c", "in blank, Open": "ac", "blank or = Open": "ac", "= Open or =blank": "ac",
		"not blank": "abde", "<> blank": "abde", "<> Open and <> blank": "bde",
		`= "blank"`: "bd", `in "Blank", Open`: "abd", `in "blank", blank`: "bcd", `<> "blank"`: "ace", `= "blank" and <> x`: "bd",
	} {
		if got := shows(t, cond, cells); got != want {
			t.Errorf("%s shows %s, want %s", cond, got, want)
		}
		c, notes, err := Build(0, cond, cells, false)
		if err != nil {
			t.Fatal(cond, err)
		}
		if said := strings.Contains(c.Words(false, false), `"blank"`); said != strings.Contains(strings.ToLower(cond), `"blank"`) {
			t.Errorf("%s is said as %s", cond, c.Words(false, false))
		}
		if doubt := strings.Contains(cond, "blank") && cond != "blank" && cond != "not blank" && strings.Contains(strings.ReplaceAll(strings.ToLower(cond), `"blank"`, ""), "blank"); doubt != (len(notes) > 0) {
			t.Errorf("%s: notes %q", cond, notes)
		}
	}
}

// A number written in groups is not two numbers of a list.
func TestGroupedNumber(t *testing.T) {
	cells := numbersOf(1, 234.5, 1234.5, 5)
	if got := shows(t, "in 1,234.5", cells); got[0] != '!' {
		t.Errorf("in 1,234.5 shows %s", got)
	}
	if got := shows(t, "in 1, 5", cells); got != "ad" {
		t.Errorf("in 1, 5 shows %s, want ad", got)
	}
}

// Who hides a row: a filter, one beside it, or a hand.
func TestHidingOf(t *testing.T) {
	s := &grid.Sheet{Name: "S", HiddenRows: []grid.Run{{From: 3, To: 4}, {From: 8, To: 9}}}
	for row, v := range []string{"State", "Open", "Shut", "Shut", "Open"} {
		s.Set(row+1, 1, grid.Cell{Kind: grid.Text, Text: v})
		s.Set(row+1, 5, grid.Cell{Kind: grid.Text, Text: v})
	}
	big := grid.Range{R1: 1, C1: 1, R2: 5, C2: 1}
	xml := `<autoFilter ref="A1:A5"><filterColumn colId="0"><filters><filter val="Open"/></filters></filterColumn></autoFilter>`
	s.Tables = []grid.NamedTable{{Name: "Big", Range: big, Filter: true, Choice: true, FilterXML: xml}, {Name: "Small", Range: grid.Range{R1: 1, C1: 5, R2: 9, C2: 5}, Filter: true}}
	wb := &grid.Workbook{Sheets: []*grid.Sheet{s}}
	h := HidingOf(wb, s)
	if len(h.By) != 1 || h.By[0].Name() != "table Big" || CountRuns(h.By[0].Hidden) != 2 || len(h.ByHand) != 1 || h.ByHand[0] != (grid.Run{From: 8, To: 9}) {
		t.Fatalf("hiding: %+v", h)
	}
	for _, on := range Of(wb, s) {
		if on.Table == "Small" && on.HiddenBy() != "by hand and by the filter on table Big" {
			t.Errorf("hidden %s", on.HiddenBy())
		}
	}
	if says := MovedWords([]grid.Run{{From: 3, To: 4}}, []grid.Run{{From: 2, To: 2}, {From: 4, To: 4}}, 2, 5); says != "row 3 shows now, row 2 no longer shows" {
		t.Error(says)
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
	twice := []string{"Name", "Amount", "Amount"}
	if _, _, err := Split("Amount > 5", twice, 1); err == nil || !strings.Contains(err.Error(), "are called Amount: B, C") {
		t.Errorf("one of two columns of one name is taken: %v", err)
	}
	if col, cond, err := Split("Amount (C) > 5", twice, 1); err != nil || col != 2 || cond != "> 5" {
		t.Errorf("Amount (C) > 5: %d %q %v", col, cond, err)
	}
	if _, _, err := Split("Nets > 5", labels, 2); err == nil {
		t.Error("a word that only begins with a header is taken for it")
	}
}

// Above average compares to 15 digits, as Excel does: of six times 0.1 none is above
// the average and none below, though it comes to 0.09999999999999999.
func TestAverageOfEqualFigures(t *testing.T) {
	for _, c := range []struct {
		vals         []float64
		above, below string
	}{
		{[]float64{0.1, 0.1, 0.1, 0.1, 0.1, 0.1}, "", ""},
		{[]float64{0.1, 0.1, 0.1, 0.1, 0.1, 0.2}, "f", "abcde"},
		{[]float64{1, 2, 3}, "c", "a"},
	} {
		if got := shows(t, "above average", numbersOf(c.vals...)); got != c.above {
			t.Errorf("%v: %q are above average, not %q", c.vals, got, c.above)
		}
		if got := shows(t, "below average", numbersOf(c.vals...)); got != c.below {
			t.Errorf("%v: %q are below average, not %q", c.vals, got, c.below)
		}
	}
}
