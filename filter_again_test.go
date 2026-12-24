package sheets_test

import (
	"strings"
	"testing"

	"github.com/eemax/sheets"
)

// Filters and fills made again after an earlier change was taken out: what the
// conditions name, which rows show then, where a series stands; or why not.
func TestAgainFilterFill(t *testing.T) {
	const base = "sheet add S\nset S!A1 name S!B1 price S!C1 qty S!A2 ash S!B2 5 S!C2 1 S!A3 bay S!B3 9 S!C3 2 S!A4 cob S!B4 7 S!C4 3 S!A5 dun S!B5 3 S!C5 4"
	for _, c := range []struct {
		what  string
		lines string // the first is taken out
		ask   string // of what is left
		want  string // in what it says; or in why it is refused
	}{
		{"a letter goes with its column", "cols insert S!B\nfilter S!A1:D5 'C > 5'", "filter S", "S!A1:C5: 2 of 4 rows shown, 2 hidden\n  price > 5"},
		{"and within a name", "cols insert S!B\nfilter S!A1:D5 'price (C) > 5'", "filter S", "price > 5"},
		{"a column that is gone", "set S!D1 extra S!D2 1 S!D3 2 S!D4 3 S!D5 4\nfilter S 'extra > 2'", "", "starts with no column"},
		{"a name that is another column's then", "set S!B1 qty S!C1 price\nfilter S 'price > 2'", "", "a column it names is another one then"},
		{"rows are judged by what they hold there", "set S!B2 50\nfilter S 'price > 6'", "filter S", "2 of 4 rows shown"},
		{"a value it was judged by", "set S!B2 50\nfilter S 'price top 1'", "read S", "bay"},
		{"rows in another order", "sort S!A2:C5 price\nfilter S 'price > 6'", "view S", "hidden"},
		{"the condition before it", "filter S 'price > 6'\nfilter S 'qty > 2'", "filter S", "2 of 4 rows shown, 2 hidden\n  qty > 2"},
		{"a condition cleared that is not there", "filter S 'price > 6' 'qty > 1'\nfilter S --clear qty", "", "no filter"},
		{"no filter to take off", "filter S 'price > 6'\nfilter S --off", "", "no filter"},
		{"a filter cleared by letter", "cols insert S!B\nfilter S!A1:D5 'price > 6' 'qty > 2'\nfilter S --clear C", "filter S", "qty > 2"},
		{"and by the sheet alone", "rows insert S!3\nfilter S!A1:C6 'price > 6'\nfilter S --clear", "filter S", "all 4 rows show"},
		{"taken off", "cols insert S!A\nfilter S 'price > 6'\nfilter S --off", "filter S", "has no filter"},
		{"a range with rows back in it", "rows delete S!3\nfilter S!A1:C4 'price > 6'", "filter S", "S!A1:C5: 2 of 4 rows shown"},
		{"a row back right below it", "rows delete S!5\nfilter S!A1:C4 'price > 6'", "", "came right beside it"},

		{"a series goes where its cells went", "rows insert S!1\nfill S!E3:E6 Jan", "read S!E2:E5", "Apr"},
		{"by --count too", "cols insert S!A\nfill S!F1 5 --step 5 --count 4", "read S!E1:E4", "20"},
		{"where a row is back within it", "rows delete S!3\nfill S!B2:B4 1 2", "", "did not stay together"},
		{"where one of its rows was put in", "rows insert S!3\nfill S!B2:B6 1 2", "", "some rows or columns of S!B2:B6 are not there any more"},
		{"beyond the cells it names", "rows insert S!4\nfill S!F2 1 2 --count 5", "", "are not there any more"},
		{"rows in another order", "sort S!A2:C5 price\nfill S!C2:C5 1 2", "", "a series goes by the order of its cells"},
		{"within one of them", "sort S!A2:C5 price\nfill S!B3:D3 1 2", "read S!B2:D2", "3"},
		{"a formula it starts from", "cols insert S!B\nfill S!E2:E5 =C2*2", "read S!D2:D5 --formulas", "=B5*2"},
		{"two of them in turn", "rows insert S!1\nfill S!E3:E6 =B3 =C4", "read S!E2:E5 --formulas", "=C5"},
		{"a row of its own", "rows insert S!1\nfill S!E3:E6 =B{r}+1", "read S!E2:E5 --formulas", "=B5+1"},
		{"a formula there is", "rows insert S!1\nset S!E3 =B3*2\nfill S!E3:E6", "read S!E2:E5 --formulas", "=B5*2"},
		{"that reads a row gone", "rows insert S!3\nset S!E6 =B2\nfill S!E6:E8", "", "reads what is not there any more"},
		{"that would read other cells", "rows delete S!3\nset S!E6 =B2\nfill S!E6:E8", "", "would read other cells"},
		{"what it starts from is another then", "set S!B2 100\nfill S!B2:C2 --count 5 --right", "read S!B2:F2", "-"},
	} {
		h := ledHistory(t, base, strings.Split(c.lines, "\n")...)
		g, err := h.Without(0)
		if c.ask == "" {
			if err == nil || !strings.Contains(err.Error(), c.want) {
				last := ""
				if err == nil {
					last = "; it is made as " + g.Changes()[1].Commands[0].String()
				}
				t.Errorf("%s: %q is refused by %v, not %q%s", c.what, c.lines, err, c.want, last)
			}
			continue
		}
		if err != nil {
			t.Errorf("%s: %q: %v", c.what, c.lines, err)
			continue
		}
		cs, err := sheets.Parse(c.ask)
		if err != nil {
			t.Fatal(err)
		}
		r, err := g.Now().Run(cs...)
		if err != nil {
			t.Errorf("%s: %v", c.what, err)
		} else if !strings.Contains(r.Said[0].Text, c.want) {
			t.Errorf("%s: without the first of %q, it says\n%swith no %q in it", c.what, c.lines, r.Said[0].Text, c.want)
		}
		if back, err := g.With(0); err != nil {
			t.Errorf("%s: put back: %v", c.what, err)
		} else if a, b := everyState(h.Now()), everyState(back.Now()); stateDiffers(a, b) != "" {
			t.Errorf("%s: put back, %s", c.what, stateDiffers(a, b))
		}
	}
}
