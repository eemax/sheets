package sheets

import (
	"fmt"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// sameView compares how two workbooks are drawn.
func sameView(a, b *Workbook) error {
	for _, sheet := range a.Sheets() {
		x, errX := a.View(sheet)
		y, errY := b.View(sheet)
		if fmt.Sprint(errX) != fmt.Sprint(errY) {
			return fmt.Errorf("%s: %v and %v", sheet, errX, errY)
		}
		if errX != nil {
			continue
		}
		if p, q := told(x), told(y); p != q {
			return fmt.Errorf("%s is drawn as\n%s\nand\n%s", sheet, p, q)
		}
		if p, q := x.Reach(), y.Reach(); p != q {
			return fmt.Errorf("%s reaches %v and %v", sheet, p, q)
		}
		r := x.Reach()
		r.Row1, r.Col1, r.Row2, r.Col2 = 1, 1, min(r.Row2+1, 60), min(r.Col2+1, 30)
		seen := map[Place]string{}
		for p, s := range x.Seen(r) {
			seen[p] = fmt.Sprintf("%+v", deref(s))
		}
		for p, s := range y.Seen(r) {
			if t := fmt.Sprintf("%+v", deref(s)); t != seen[p] {
				return fmt.Errorf("%v is seen as\n%s\nand\n%s", p, seen[p], t)
			}
		}
	}
	return nil
}

func deref(s Seen) any {
	bar, icon := Bar{}, Icon{}
	if s.Bar != nil {
		bar = *s.Bar
	}
	if s.Icon != nil {
		icon = *s.Icon
	}
	s.Bar, s.Icon = nil, nil
	return []any{s, bar, icon}
}

func told(v *View) string {
	var out strings.Builder
	x := reflect.ValueOf(v).Elem()
	for i := range x.NumField() {
		if f := x.Type().Field(i); f.IsExported() {
			fmt.Fprintf(&out, "%s %+v\n", f.Name, x.Field(i).Interface())
		}
	}
	return out.String()
}

// What the package says of a look is all that is read of it.
func TestLookWhole(t *testing.T) {
	a, b := reflect.TypeOf(xlsx.CellLook{}), reflect.TypeOf(Look{})
	for i := range a.NumField() {
		if _, ok := b.FieldByName(a.Field(i).Name); !ok {
			t.Errorf("a cell's %s is read, and not told", a.Field(i).Name)
		}
	}
	// Filled one by one, each comes through.
	for i := range a.NumField() {
		l := reflect.New(a).Elem()
		switch f := l.Field(i); f.Kind() {
		case reflect.String:
			f.SetString("x")
		case reflect.Bool:
			f.SetBool(true)
		case reflect.Int:
			f.SetInt(7)
		case reflect.Float64:
			f.SetFloat(7)
		case reflect.Struct:
			f.Field(0).SetString("thin")
		}
		if got := reflect.ValueOf(lookOf(l.Interface().(xlsx.CellLook))).FieldByName(a.Field(i).Name); got.IsZero() {
			t.Errorf("a cell's %s is lost", a.Field(i).Name)
		}
	}
}

// Who reads a cell, and what a formula reads, say the same from both ends.
func TestReads(t *testing.T) {
	formulas, reads := 0, 0
	for _, file := range books(t) {
		w := opened(t, file)
		if w == nil {
			continue
		}
		for _, sheet := range w.Sheets() {
			for p, c := range w.Cells(w.Used(sheet)) {
				if c.Formula == "" {
					continue
				}
				formulas++
				areas, all := w.Reads(p)
				for _, a := range areas {
					q := Place{a.Sheet, a.Row1, a.Col1}
					by, maybe := w.ReadBy(q)
					if reads++; !slices.Contains(by, p) && (all || !slices.Contains(maybe, p)) {
						t.Errorf("%s: %v reads %v, whose readers are %v, and maybe %v", filepath.Base(file), p, q, by, maybe)
					}
				}
			}
		}
	}
	if formulas < 300 || reads < 400 {
		t.Errorf("%d formulas, %d reads: too few to tell", formulas, reads)
	}
}

func TestView(t *testing.T) {
	w, err := New("a.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(
		Command{Words: []string{"write", "Costs!A1"}, Input: "Item\tCost\nCup\t3\nJug\t9\nBowl\t12\n"},
		Cmd("cond", "Costs!B2:B4", ">", "5", "fill=FFC7CE", "color=9C0006"),
		Cmd("style", "Costs!A2", "bold", "fill=yellow"),
		Cmd("view", "Costs", "--freeze", "A2"),
	)
	if err != nil {
		t.Fatal(err)
	}
	v, err := c.After.View("costs")
	if err != nil {
		t.Fatal(err)
	}
	if v.Sheet != "Costs" || v.FrozenRows != 1 || v.FrozenCols != 0 || len(v.Rules) != 1 {
		t.Errorf("%+v", v)
	}
	var got []string
	for p, s := range v.Seen(Area{"Costs", 2, 1, 4, 2}) {
		if s.Fill != "" || s.Own.Fill != "" {
			got = append(got, fmt.Sprint(p, " ", s.Own.Fill, ">", s.Fill, " ", s.Color, " ", s.By))
		}
	}
	want := []string{"Costs!A2 #FFFF00>#FFFF00 #000000 []", "Costs!B3 >#FFC7CE #9C0006 [0]", "Costs!B4 >#FFC7CE #9C0006 [0]"}
	if !slices.Equal(got, want) {
		t.Errorf("seen %q, not %q", got, want)
	}
}

// The same look crosses the table edge. Only its part inside the table
// follows the key, even for blanks and before the sorted file is written.
func TestHeldSortBlankLooks(t *testing.T) {
	w, err := New("orders.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w = run(t, w, "set", "S!A1", "Key", "S!B1", "Qty", "S!A2", "z", "S!A3", "a").After
	w = run(t, w, "table", "add", "S!A1:B3", "Orders").After
	w = run(t, w, "style", "S!B2:C2", "format=0.00").After
	w = run(t, w, "style", "S!B3:C3", "format=0.000").After
	sorted := run(t, w, "sort", "Orders", "Key").After
	v, err := sorted.View("S")
	if err != nil {
		t.Fatal(err)
	}
	if got := sorted.Cell(Place{"S", 2, 1}).String(); got != "a" {
		t.Fatalf("A2 = %q after sort", got)
	}
	for row, want := range [][2]string{{"0.000", "0.00"}, {"0.00", "0.000"}} {
		got := [2]string{v.Look(row+2, 2).NumberFormat, v.Look(row+2, 3).NumberFormat}
		if got != want {
			t.Errorf("row %d: formats inside and beside the table %v, want %v", row+2, got, want)
		}
	}
	b, err := sorted.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	if err := sameView(sorted, mustOpen(t, b)); err != nil {
		t.Error(err)
	}
}
