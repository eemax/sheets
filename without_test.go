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

// goods are out of the order of their names; sorted, each stands in another's row.
const goods = `write t!A1 <<END
name	price	qty
d	40	4
a	5	1
c	30	3
e	50	9
b	20	2
END
sheet add u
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
		{"a block typed beside those sorted", orders, []string{"rows delete Orders!3", "sort Orders!A1:E5 Item", "write Orders!G2 <<END\nbag\ncup\npad\npen\nEND"}, "", "with a gap"},
		// Something stands in the column beside, before the rows are sorted.
		{"a column filled, with a cell taken in it", orders + "set Orders!G5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "set Orders!G2:G6 '=E2*2'"},
			"sort Orders!A1:E6 Item\nset Orders!G2:G6 '=E2*2'", ""},
		{"the same in an Excel table", table + "\nset Orders!G5 x", []string{"rows insert Orders!3", "sort Sales Item", "set Orders!G2:G6 '=E2*2'"},
			"sort Sales Item\nset Orders!G2:G6 '=E2*2'", ""},
		{"the same, taken on the way", orders, []string{"rows insert Orders!3", "set Orders!G5 x", "sort Orders!A1:E7 Item", "set Orders!G2:G6 '=E2*2'"},
			"set Orders!G4 x\nsort Orders!A1:E6 Item\nset Orders!G2:G6 '=E2*2'", ""},
		{"the same right beside", orders + "set Orders!F5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "set Orders!F2:F6 '=E2*2'"},
			"sort Orders!A1:E6 Item\nset Orders!F2:F6 '=E2*2'", ""},
		{"the same with a row that is back", orders + "set Orders!G5 x", []string{"rows delete Orders!3", "sort Orders!A1:E5 Item", "set Orders!G2:G5 '=E2*2'"},
			"sort Orders!A1:E6 Item\nset Orders!G2 '=E2*2' Orders!G3 '=E3*2' Orders!G5 '=E5*2' Orders!G6 '=E6*2'", ""},
		{"a rule over it", orders + "set Orders!G5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "cond Orders!G2:G6 '=E2>20' fill=red"},
			"sort Orders!A1:E6 Item\ncond Orders!G2:G6 '=E2>20' fill=red", ""},
		{"a formula there that reads a rate beside", orders + "set Orders!G5 x Orders!I3 1.25", []string{"rows insert Orders!7", "rows insert Orders!3", "sort Orders!A1:E7 Item", "set Orders!G2:G6 '=E2*$I$4'"},
			"rows insert Orders!3\nsort Orders!A1:E7 Item\nset Orders!G2:G6 '=E2*$I$4'", ""},
		{"values copied there", orders + "set Orders!G5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "copy Orders!E2:E6 Orders!G2 --values"}, "", "cannot be told"},
		{"one value in all of it", orders + "set Orders!G5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "set Orders!G2:G6 5"}, "", "cannot be told"},
		{"a look on all of it", orders + "set Orders!G5 x", []string{"rows insert Orders!3", "sort Orders!A1:E7 Item", "style Orders!G2:G6 fill=yellow"}, "", "cannot be told"},
		{"one value, and the rows are the same", orders + "set Orders!G5 x", []string{"sort Orders!A1:E6 Item", "set Orders!G2:G6 5"}, "set Orders!G2:G6 5", ""},
		{"a word right beside, in a free cell", orders + "set Orders!F4 x", []string{"sort Orders!A1:E6 Item", "set Orders!F2 late"}, "set Orders!F6 late", ""},
		{"a word right beside, where x stands", orders + "set Orders!F6 x", []string{"sort Orders!A1:E6 Item", "set Orders!F2 late"}, "", "would stand there too"},
		{"what was there itself, given another value", orders + "set Orders!F2 x", []string{"sort Orders!A1:E6 Item", "set Orders!F2 y"}, "set Orders!F2 y", ""},
		{"a list of its own beside", orders + "set Orders!G2 1 Orders!H2 2 Orders!G3 3 Orders!H3 4 Orders!G4 5", []string{"sort Orders!A1:E6 Item", "set Orders!I2:I3 '=G2*H2'\nset Orders!H4 6"},
			"set Orders!I2:I3 '=G2*H2'\nset Orders!H4 6", ""},
		{"a formula elsewhere that reads a free cell there", orders + "set Orders!G5 x", []string{"sort Orders!A1:E6 Item", "set Orders!A20 '=G2'"}, "", "cannot be told"},
		{"a link to a free cell there", orders + "set Orders!G5 x", []string{"sort Orders!A1:E6 Item", "link Orders!A20 '#Orders!G2'"}, "", "cannot be told"},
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
		{"a rate beside those sorted, with a gap", orders, []string{"sort Orders!A1:E6 Item", "set Orders!H2 0.25", "set Orders!F2:F6 '=E2*$H$2'", "style Orders!H2 fill=yellow"}, "", "with a gap"},
		{"a rate right beside them", orders, []string{"sort Orders!A1:E6 Item", "set Orders!F2 0.25", "set Orders!H1 '=E2*$F$2'"}, "", "some of the rows that were sorted"},
		{"a sum beside them, read elsewhere", orders, []string{"sort Orders!A1:E6 Item", "set Orders!H2 '=SUM(E2:E6)'", "set Report!A1 '=Orders!H2'"}, "", "with a gap"},
		{"a small table beside them", orders, []string{"sort Orders!A1:E6 Item", "write Orders!H1 <<END\nFrom\tRate\n0\t1\n10\t2\n30\t3\nEND", "set Orders!F2:F6 '=VLOOKUP(E2,$H$2:$I$4,2)'"}, "", "with a gap"},
		{"a small table as high as they are", orders, []string{"sort Orders!A1:E6 Item", "write Orders!H2 <<END\na\t1\nb\t2\nc\t3\nd\t4\ne\t5\nEND"}, "", "with a gap"},
		{"a chart beside them", orders, []string{"sort Orders!A1:E6 Item", "chart add Orders!B1:C6 --at H2 --type bar"}, "chart add Orders!B1:C6 --at H2 --type bar", ""},
		{"a word that kept a column apart", orders, []string{"set Orders!G3 note", "sort Orders!A1:E6 Item", "set Orders!G6 paid", "style Orders!A2:F2 fill=yellow"},
			"sort Orders!A1:E6 Item\nset Orders!G6 paid\nstyle Orders!A2:F2 fill=yellow", ""},
		{"a total row over which a row was added", orders, []string{"set Orders!A7 Total Orders!E7 '=SUM(E2:E6)'", appended("O-6", "Hat"), "set Orders!F2:F7 '=E2*2'", "set Orders!C7 44"},
			appended("O-6", "Hat") + "\nset Orders!F2:F7 '=E2*2'\nset Orders!C7 44", ""},
		{"a column of an Excel table, and a row added", table, []string{"cols insert 'Sales[Net]' '=[@Price]*2' --before Total", appended("O-6", "Hat"), "set Orders!F7 5", "set Report!A1 '=SUM(Orders!F2:F7)'"},
			appended("O-6", "Hat") + "\nset Orders!E7 5\nset Report!A1 '=SUM(Orders!E2:E7)'", ""},
		{"a name for rows of which the last is back", orders, []string{"rows delete Orders!6", "name Orders!E2:E5 Totals"}, "", "right beside it"},
		{"an Excel table of them", orders, []string{"rows delete Orders!6", "table add Orders!A1:E5 --name Sales"}, "", "right beside it"},
		{"a sort of them", orders, []string{"rows delete Orders!6", "sort Orders!A1:E5 Item"}, "", "right beside it"},
		{"a chart of them", orders, []string{"rows delete Orders!6", "chart add Orders!B1:C5 --at H2 --type bar"}, "", "right beside it"},
		{"cells one by one, and a row of them is gone", orders, []string{appended("O-6", "Hat"), "set Orders!F2 a Orders!F3 b Orders!F4 c Orders!F5 d Orders!F6 e Orders!F7 f"},
			"set Orders!F2 a Orders!F3 b Orders!F4 c Orders!F5 d Orders!F6 e", ""},
		{"a report of a query, of other numbers", orders, []string{"set Orders!D2 9", "query 'select Item, Total from Orders order by Total' --into Rep", "style Rep!B2:B6 format=0.00", "set Rep!B8 '=SUM(B2:B6)'", "chart add Rep --at E2 --type bar"},
			"query 'select Item, Total from Orders order by Total' --into Rep\nstyle Rep!B2:B6 format=0.00\nset Rep!B8 '=SUM(B2:B6)'\nchart add Rep --at E2 --type bar", ""},
		{"a word beside a row of a report that has the same rows", orders, []string{"set Orders!D2 9", "query 'select Item, Total from Orders order by Item' --into Rep", "set Rep!C3 yes"},
			"query 'select Item, Total from Orders order by Item' --into Rep\nset Rep!C3 yes", ""},
		{"a word beside a row of one that has others", orders, []string{"set Orders!D2 900", "query 'select Item, Total from Orders order by Total' --into Rep", "set Rep!C2 yes"}, "", "of a query's result that has other rows now"},
		{"a word on a row of such a report", orders, []string{"set Orders!D2 9", "query 'select Item, Total from Orders order by Total' --into Rep", "set Rep!A3 Ink!"}, "", "not there any more"},
		{"cells set aside, of a row", goods, []string{"sort t!A2:C6 A", "move t!B3:C3 t!E3"}, "", "with a gap"},
		{"cells set aside, of a row that has none", goods, []string{"sort t!A2:C6 A", "move t!B2:C2 t!B9"}, "move t!B3:C3 t!B9", ""},
		{"a row set aside", goods, []string{"sort t!A2:C6 A", "move t!A2:C2 t!A9"}, "move t!A3:C3 t!A9", ""},
		{"a name for a row", goods, []string{"sort t!A2:C6 A", "name t!A2:C2 Top"}, "name t!A3:C3 Top", ""},
		{"a name for a row, and its sum", goods, []string{"sort t!A2:C6 A", "name t!A2:C2 Top", "set t!B9 '=SUM(Top)'"},
			"", "name Top"},
		{"a name there was, for a place", goods + "name t!B2 First\n", []string{"sort t!A2:C6 A", "set t!B9 '=First*2'"}, "", "First"},
		{"a name for some rows, that came apart", goods, []string{"sort t!A2:C6 A", "name t!B2:B3 Some"}, "", "do not stand together"},
		{"a formula on another sheet, of a row", goods, []string{"sort t!A2:C6 A", "set u!A1 =t!B2"}, "", "some of the rows that were sorted"},
		{"one below the table", goods, []string{"sort t!A2:C6 A", "set t!B9 =B2"}, "", "some of the rows that were sorted"},
		{"one beside it", goods, []string{"sort t!A2:C6 A", "set t!H1 =B2"}, "", "some of the rows that were sorted"},
		{"one on another sheet, of a row that stayed", goods, []string{"sort t!A2:C6 C", "set u!A1 =t!B2"}, "", "some of the rows that were sorted"},
		{"of some rows that are the same ones", goods, []string{"sort t!A3:C4 A", "set u!A1 '=SUM(t!B2:B4)'"}, "set u!A1 '=SUM(t!B2:B4)'", ""},
		{"of some rows, the last of which stayed", goods, []string{"sort t!A3:C6 B:desc", "set u!A1 '=SUM(t!B2:B4)'"}, "", "some of the rows that were sorted"},
		{"a dropdown of some rows", goods, []string{"sort t!A2:C6 A", "validate t!E9 list '=t!$A$2:$A$3'"}, "", "some of the rows that were sorted"},
		{"the third of them", goods, []string{"sort t!A2:C6 A", "set u!A1 '=INDEX(t!B2:B6,3)'"}, "", "order of the rows"},
		{"the third row below a header", goods, []string{"sort t!A2:C6 A", "set u!A1 '=HLOOKUP(\"price\",t!A1:C6,3,FALSE)'"}, "", "order of the rows"},
		{"the one after that found", goods, []string{"sort t!A2:C6 A", "set u!A1 '=INDEX(t!B2:B6,MATCH(\"c\",t!A2:A6,0)+1)'"}, "", "order of the rows"},
		{"the one found", goods, []string{"sort t!A2:C6 A", "set u!A1 '=INDEX(t!B2:B6,MATCH(\"c\",t!A2:A6,0))'"}, "set u!A1 '=INDEX(t!B2:B6,MATCH(\"c\",t!A2:A6,0))'", ""},
		{"a row of which a part went down below a new header", goods, []string{"table add t!A3:C6 Goods --no-header", "rows insert t!5"}, "", "stand in another row"},
		{"a query's result put over a row that was moved there", goods, []string{"move t!A6:C6 u!A1", "query 'select name from x' --table x=t!A1:C5 --into u!C1"}, "", "do not stand together"},
		{"a block written over one", goods, []string{"move t!A2:C2 u!A1", "write u!A1 <<END\nx\ty\n1\t2\nEND"}, "", "places now"},
		{"a script, over rows in another order", goods, []string{"sort t!A2:C6 A", "do <<'END'\nset t!B2 7\nEND"}, "", "cannot be told from its words"},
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
			if a, b := run(left.Now(), "name --list").Said[0].Text, run(want, "name --list").Said[0].Text; a != b {
				t.Errorf("its names: %s, by hand %s", a, b)
			}
			for _, s := range want.Sheets() {
				a, _ := left.Now().View(s)
				b, _ := want.View(s)
				if x, y := fmt.Sprintf("%+v %+v %v %+v %+v", a.Rules, a.Validations, a.FrozenRows, a.Charts, looksOf(a)), fmt.Sprintf("%+v %+v %v %+v %+v", b.Rules, b.Validations, b.FrozenRows, b.Charts, looksOf(b)); x != y {
					t.Errorf("%s has %s, by hand %s", s, x, y)
				}
			}
		})
	}
}

// looksOf are the fills of a sheet's first cells.
func looksOf(v *View) (out []string) {
	for r := range 12 {
		for c := range 12 {
			if fill := v.Look(r+1, c+1).Fill; fill != "" {
				out = append(out, fmt.Sprint(r+1, c+1, fill))
			}
		}
	}
	return out
}

func TestBlankRowWay(t *testing.T) {
	w, err := New("orders.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	cmds, err := Parse(orders)
	if err != nil {
		t.Fatal(err)
	}
	base, err := w.Run(cmds...)
	if err != nil {
		t.Fatal(err)
	}
	w = base.After
	for _, dry := range []bool{false, true} {
		args := []string{"rows", "insert", "Orders!7"}
		if dry {
			args = append(args, "--dry-run")
		}
		ch, err := w.Run(Cmd(args...))
		if err != nil {
			t.Fatal(err)
		}
		at := Place{"Orders", 7, 1}
		got, ok := ch.Way.To(at)
		want := at
		if !dry {
			want.Row++
		}
		if !ok || got != want {
			t.Errorf("dry=%v: row led to %v, %v, want %v", dry, got, ok, want)
		}
	}
}
