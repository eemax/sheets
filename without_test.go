package sheets

import (
	"fmt"
	"strings"
	"testing"
)

const orders = `write Orders!A1 <<END
Order	Item	Qty	Price	Total
O-1	Pen	3	2	=C{r}*D{r}
O-2	Ink	5	7	=C{r}*D{r}
O-3	Cup	2	11	=C{r}*D{r}
O-4	Pad	8	3	=C{r}*D{r}
O-5	Bag	1	40	=C{r}*D{r}
END
`

func appended(order, item string) string {
	return fmt.Sprintf("write Orders --append <<END\nOrder\tItem\tQty\tPrice\n%s\t%s\t2\t9\nEND", order, item)
}

// Changes with one taken out from under them, each against what the rest are when
// a person does them by hand; or refused, with a reason. Each was once a wrong
// answer that nothing told of.
func TestWithoutByHand(t *testing.T) {
	const table = orders + "table add Orders!A1:E6 --name Sales"
	hat := "rows insert Orders!5\nwrite Orders!A5 <<END\nO-9\tHat\t4\t4\t=C{r}*D{r}\nEND"
	for _, c := range []struct {
		name    string
		base    string
		changes []string // the first is taken out
		byHand  string
		refused string // instead
	}{
		{"the row it deletes is another's", orders, []string{"rows delete Orders!3", "sort Orders!A1:E5 Item", "rows delete Orders!3"},
			"sort Orders!A1:E6 Item\nrows delete Orders!3", ""},
		{"the row it deletes stands elsewhere", orders, []string{hat, "sort Orders!A1:E7 Item", "rows delete Orders!5"},
			"sort Orders!A1:E6 Item\nrows delete Orders!4", ""},
		{"the row it deletes was put in", orders, []string{hat, "sort Orders!A1:E7 Item", "rows delete Orders!4"}, "", "not there any more"},
		{"an empty row sorted to the end", orders, []string{"rows insert Orders!4", "sort Orders!A1:E7 Item", "rows delete Orders!7"}, "", "not there any more"},
		{"a row put in among those sorted", orders, []string{"rows delete Orders!3", "sort Orders!A1:E5 Item", "rows insert Orders!4\nset Orders!A4 x"},
			"sort Orders!A1:E6 Item\nrows insert Orders!5\nset Orders!A5 x", ""},
		{"a column filled beside those sorted, with a gap", orders, []string{"rows insert Orders!4 -n 2", "sort Orders!A1:E8 Item", "set Orders!G2:G6 '=E2*2'"},
			"sort Orders!A1:E6 Item\nset Orders!G2:G6 '=E2*2'", ""},
		{"a block typed beside those sorted", orders, []string{"rows delete Orders!3", "sort Orders!A1:E5 Item", "write Orders!G2 <<END\nbag\ncup\npad\npen\nEND"},
			"sort Orders!A1:E6 Item\nset Orders!G2 bag Orders!G3 cup Orders!G5 pad Orders!G6 pen", ""},
		{"a word beside a row that sorts elsewhere", orders, []string{"set Orders!C2 100", "sort Orders!A1:E6 Qty", "set Orders!F6 paid"},
			"sort Orders!A1:E6 Qty\nset Orders!F4 paid", ""},
		{"a look on a row, and on cells beside it", orders, []string{"sort Orders!A1:E6 Item", "set Orders!F2:F6 '=E2*2'", "style Orders!A2:F2 fill=yellow"},
			"set Orders!F2:F6 '=E2*2'\nstyle Orders!A6:F6 fill=yellow", ""},
		{"the second of two rows appended", orders, []string{appended("O-6", "Hat"), appended("O-7", "Cap"), "set Orders!C8 44"},
			appended("O-7", "Cap") + "\nset Orders!C7 44", ""},
		{"the same in an Excel table", table, []string{appended("O-6", "Hat"), appended("O-7", "Cap"), "set Orders!C8 44"},
			appended("O-7", "Cap") + "\nset Orders!C7 44", ""},
		{"one of three appended is deleted", orders, []string{appended("O-6", "Hat"), appended("O-7", "Cap"), appended("O-8", "Fez"), "rows delete Orders!8"},
			appended("O-7", "Cap") + "\n" + appended("O-8", "Fez") + "\nrows delete Orders!7", ""},
		{"a row appended without a header, and a column is gone", orders, []string{"cols insert Orders!C\nset Orders!C1 Note", "write Orders --append <<END\nO-6\tHat\t\t2\t9\nEND"}, "", "columns they were given to"},
		{"a row appended by its header, and a column is gone", orders, []string{"cols insert Orders!C\nset Orders!C1 Note", appended("O-6", "Hat")}, appended("O-6", "Hat"), ""},
		{"a row appended by a header given in the change", orders, []string{"set Orders!C1 Units", "write Orders --append <<END\nOrder\tItem\tUnits\nO-6\tHat\t2\nEND"}, "", "lacks: Units"},
		{"a copy of a sheet that was sorted", orders, []string{"sort Orders!A1:E6 Item", "sheet copy Orders Backup", "set Backup!C2 77"},
			"sheet copy Orders Backup\nset Backup!C6 77", ""},
		{"a copy of a sheet with a row put in", orders, []string{"rows insert Orders!3\nset Orders!A3:D3 5", "sheet copy Orders Backup", "rows delete Backup!4"},
			"sheet copy Orders Backup\nrows delete Backup!3", ""},
		{"a window over a row that is back", orders, []string{"rows delete Orders!4", "set Orders!F4:F5 '=AVERAGE(E2:E4)'"}, "", "among which some came or went"},
		{"a difference over a row that is back", orders, []string{"rows delete Orders!4", "set Orders!F3:F5 '=E3-E2'"}, "", "among which some came or went"},
		{"a rule's window over a row that is back", orders, []string{"rows delete Orders!4", "cond Orders!A4:E5 '=$E4>AVERAGE($E2:$E4)' fill=red"}, "", "among which some came or went"},
		{"two columns filled, and one put in before them", orders, []string{"cols delete Orders!A", "set Orders!F2:G6 '=B2*2'"}, "set Orders!G2:H6 '=C2*2'", ""},
		{"formulas found by the cells they name", orders, []string{"rows insert Orders!2", "replace --formulas 'C4*D4' 'C4+D4' Orders"}, "", "stand elsewhere now"},
		{"the first of a running total is another", orders, []string{"sort Orders!A1:E6 Item", "set Orders!F2 '=E2'\nset Orders!F3:F6 '=F2+E3'"}, "", "that were sorted"},
		{"a name given in the change", orders + "set Orders!H1 1.2\nname Orders!H1 Rate", []string{"name --rename Rate VAT", "set Orders!F2:F6 '=E2*VAT'"}, "", "the name VAT"},
		{"a header given in the change", table, []string{"set Orders!C1 Units", "set Orders!H1 '=SUM(Sales[Units])'"}, "", "the column Units"},
		{"a row written into a row put in", orders, []string{"rows insert Orders!7", "write Orders!A7 <<END\nO-6\tHat\t2\t9\nO-7\tCap\t3\t8\nEND"}, "", "row 7 of Orders"},
		{"a total whose last row is back", orders, []string{"rows delete Orders!6", "set Orders!E6 '=SUM(E2:E5)'"}, "", "next to which others came"},
		{"a total whose first row is back", orders, []string{"rows delete Orders!2", "set Orders!E6 '=SUM(E2:E5)'"}, "", "next to which others came"},
		{"a total with a row back in the middle", orders, []string{"rows delete Orders!4", "set Orders!E6 '=SUM(E2:E5)'"}, "set Orders!E7 '=SUM(E2:E6)'", ""},
		{"a formula of several values", orders, []string{"sort Orders!A1:E6 Item", "set Orders!F2 '=C2:C6*2'"}, "", "several values"},
		{"a list beside rows that were sorted", orders, []string{"sort Orders!A1:E6 Item", "validate Orders!F2 list '=$B$2:$B$6'"}, "validate Orders!F6 list '=$B$2:$B$6'", ""},
		{"rows frozen", orders, []string{"rows insert Orders!1 -n 2", "view Orders --freeze 3"}, "view Orders --freeze 1", ""},
		{"a row deleted that a query taken out had a part of", orders, []string{"query 'select Item from Orders' --into Orders!H1", "rows delete Orders!3"}, "rows delete Orders!3", ""},
	} {
		t.Run(c.name, func(t *testing.T) {
			run := func(w *Workbook, script string) *Change {
				t.Helper()
				cmds, err := Parse(script)
				if err != nil {
					t.Fatal(err)
				}
				ch, err := w.Run(cmds...)
				if err != nil {
					t.Fatalf("%s: %v", script, err)
				}
				return ch
			}
			w, err := New("orders.xlsx")
			if err != nil {
				t.Fatal(err)
			}
			w = run(w, c.base).After
			h := NewHistory(w)
			for _, s := range c.changes {
				if h, err = h.Then(run(h.Now(), s)); err != nil {
					t.Fatal(err)
				}
			}
			left, err := h.Without(0)
			if c.refused != "" {
				if err == nil || !strings.Contains(err.Error(), c.refused) {
					t.Fatalf("not refused with %q: %v", c.refused, err)
				}
				return
			}
			if err != nil {
				t.Fatal(err)
			}
			want := run(w, c.byHand).After
			if err := sameCells(left.Now(), want); err != nil {
				t.Fatal(err)
			}
			for _, s := range want.Sheets() {
				a, _ := left.Now().View(s)
				b, _ := want.View(s)
				if x, y := fmt.Sprint(a.Rules, a.Validations, a.FrozenRows), fmt.Sprint(b.Rules, b.Validations, b.FrozenRows); x != y {
					t.Errorf("%s has %s, by hand %s", s, x, y)
				}
			}
		})
	}
}
