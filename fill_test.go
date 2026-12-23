package sheets

import (
	"fmt"
	"slices"
	"strings"
	"testing"
)

// The formulas of a range, once what was before them is taken out or put in:
// each cell's, by the name in column A of its row.
func TestAgainFills(t *testing.T) {
	base, err := New("list.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := base.Run(Command{Words: []string{"write", "S!A1"}, Input: "Name,Price,Qty\nc,30,3\na,10,1\ne,50,5\nb,20,2\nd,40,4\n"})
	if err != nil {
		t.Fatal(err)
	}
	base = c.After
	insert, sort, del := Cmd("rows", "insert", "S!4"), Cmd("sort", "S!A1:C6", "A"), Cmd("rows", "delete", "S!4")
	for _, x := range []struct {
		name    string
		first   Command
		change  []Command
		want    string // the formulas of D by name, and ! where it is refused
		refused string
	}{
		{name: "its own row, a row in", first: insert, change: []Command{Cmd("set", "S!D2:D7", "=B2*2")}, want: "c=B2*2 a=B3*2 e=B4*2 b=B5*2 d=B6*2"},
		{name: "its own row by {r}, a row in", first: insert, change: []Command{Cmd("set", "S!D2:D7", "=B{r}*2")}, want: "c=B2*2 a=B3*2 e=B4*2 b=B5*2 d=B6*2"},
		{name: "its own row, a row out", first: del, change: []Command{Cmd("set", "S!D2:D5", "=B2*2")}, want: "c=B2*2 a=B3*2 e= b=B5*2 d=B6*2"},
		{name: "a fixed cell among those sorted", first: sort, change: []Command{Cmd("set", "S!D2:D6", "=B2*2+$B$2")}, want: "c=B2*2+$B$2 a=B3*2+$B$2 e=B4*2+$B$2 b=B5*2+$B$2 d=B6*2+$B$2"},
		{name: "a running total, a sort", first: sort, change: []Command{Cmd("set", "S!D2:D6", "=N(D1)+B2")}, want: "c=N(D1)+B2 a=N(D2)+B3 e=N(D3)+B4 b=N(D4)+B5 d=N(D5)+B6"},
		{name: "a running total, a row in", first: insert, change: []Command{Cmd("set", "S!D2:D7", "=N(D1)+B2")}, want: "c=N(D1)+B2 a=N(D2)+B3 e=N(D3)+B4 b=N(D4)+B5 d=N(D5)+B6"},
		{name: "two rows up, a row in between", first: insert, change: []Command{Cmd("set", "S!D3:D7", "=B1&B3")}, refused: "came or went"},
		{name: "a share of all, a sort", first: sort, change: []Command{Cmd("set", "S!D2:D6", "=B2/SUM(B$2:B$6)")}, want: "c=B2/SUM(B$2:B$6) a=B3/SUM(B$2:B$6) e=B4/SUM(B$2:B$6) b=B5/SUM(B$2:B$6) d=B6/SUM(B$2:B$6)"},
		{name: "a running sum, a sort", first: sort, change: []Command{Cmd("set", "S!D2:D6", "=SUM(B$2:B2)")}, want: "c=SUM(B$2:B2) a=SUM(B$2:B3) e=SUM(B$2:B4) b=SUM(B$2:B5) d=SUM(B$2:B6)"},
		{name: "one cell, a sort", first: sort, change: []Command{Cmd("set", "S!D2", "=B2*2")}, want: "c= a=B3*2 e= b= d="},
		{name: "one cell of another row, a sort", first: sort, change: []Command{Cmd("set", "S!D2", "=B4*2")}, refused: "were sorted"},
		{name: "one cell beside a total, a sort", first: sort, change: []Command{Cmd("set", "S!D3", "=B3/SUM(B2:B6)")}, want: "c= a= e= b=B5/SUM(B2:B6) d="},
		{name: "a copy down, a sort", first: sort, change: []Command{Cmd("set", "S!D2", "=B2*2"), Cmd("copy", "S!D2", "S!D3:D6")}, want: "c=B2*2 a=B3*2 e=B4*2 b=B5*2 d=B6*2"},
		{name: "a copy of a column, a sort", first: sort, change: []Command{Cmd("copy", "S!B2:B6", "S!D2"), Cmd("set", "S!D3", "=C3")}, want: "c= a= e= b=C5 d="},
	} {
		t.Run(x.name, func(t *testing.T) {
			before, err := base.Run(x.first)
			if err != nil {
				t.Fatal(err)
			}
			c, err := before.After.Run(x.change...)
			if err != nil {
				t.Fatal(err)
			}
			again, err := c.Again(base, before.Way.Back())
			if x.refused != "" {
				if err == nil || !strings.Contains(err.Error(), x.refused) {
					t.Errorf("it says %v", err)
				}
				return
			}
			if err != nil {
				t.Fatal(err)
			}
			var got []string
			for row := 2; row <= 6; row++ {
				got = append(got, fmt.Sprintf("%s=%s", again.After.Cell(Place{"S", row, 1}).Text, strings.TrimPrefix(again.After.Cell(Place{"S", row, 4}).Formula, "=")))
			}
			if !slices.Equal(got, strings.Fields(x.want)) {
				t.Errorf("%v\nnot %v\nby %v", got, x.want, commands([]*Change{again}))
			}
		})
	}
}
