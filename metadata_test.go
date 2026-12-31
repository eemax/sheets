package sheets

import (
	"slices"
	"strings"
	"testing"
)

func TestUndoStep(t *testing.T) {
	w, err := New("Costs.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w = run(t, w, "set", "Costs!B2", "4").After
	w = run(t, w, "cols", "delete", "Costs!G").After
	for _, test := range []struct {
		words         []string
		step, changed bool
	}{
		{[]string{"read", "Costs!A1"}, false, false},
		{[]string{"clear", "Costs!H8"}, false, false},
		{[]string{"set", "Costs!B2", "4"}, false, false},
		{[]string{"cols", "delete", "Costs!G", "--dry-run"}, false, false},
		{[]string{"cols", "delete", "Costs!G"}, true, false},
		{[]string{"rows", "insert", "Costs!8"}, true, false},
		{[]string{"set", "Costs!B2", "7"}, true, true},
		{[]string{"style", "Costs!B2", "bold"}, true, true},
	} {
		c := run(t, w, test.words...)
		if c.UndoStep() != test.step || c.Changed() != test.changed {
			t.Errorf("%v: undo=%t, changed=%t, moves=%t", test.words, c.UndoStep(), c.Changed(), c.Way.Moves())
		}
	}
	// A later entry in G belongs to what was H, not the column deleted.
	h, err := NewHistory(w).Then(run(t, w, "cols", "delete", "Costs!G"))
	if err != nil {
		t.Fatal(err)
	}
	h, err = h.Then(run(t, h.Now(), "set", "Costs!G2", "42"))
	if err != nil {
		t.Fatal(err)
	}
	h, err = h.Without(0)
	if err != nil {
		t.Fatal(err)
	}
	if got := h.Now().Cell(Place{"Costs", 2, 8}); got.Number != 42 {
		t.Errorf("after undo H2 holds %v", got)
	}
}

func TestCSVFields(t *testing.T) {
	const data = "\ufeffItem;Price;ID;Note;Last\r\nCap;\"1,2500\";0007;\"two\r\n\"\"lines\"\"\";\r\n\r\nBag;3;008\r\n"
	w, err := Begin("Costs.csv", []byte(data))
	if err != nil {
		t.Fatal(err)
	}
	csv, err := w.CSV()
	if err != nil {
		t.Fatal(err)
	}
	if !csv.DecimalComma || csv.Row(1)[0].Raw != "Item" {
		t.Fatalf("header: %+v, decimal comma %t", csv.Row(1), csv.DecimalComma)
	}
	want := []CSVField{{"Cap", "Cap"}, {`"1,2500"`, "1,2500"}, {"0007", "0007"}, {"\"two\r\n\"\"lines\"\"\"", "two\n\"lines\""}, {}}
	if got := csv.Row(2); !slices.Equal(got, want) {
		t.Fatalf("fields: %q", got)
	}
	for i, f := range want {
		if got, ok := csv.Field(2, i+1); !ok || got != f {
			t.Errorf("column %d: %q present=%t", i+1, got, ok)
		}
	}
	if _, ok := csv.Field(4, 4); ok {
		t.Error("field on a short row reported as present")
	}
	if csv.Row(0) != nil || csv.Row(3) != nil || len(csv.Row(4)) != 3 || csv.Row(5) != nil {
		t.Error("wrong blank or ragged rows")
	}
	after := run(t, w, "set", "B2", "7").After
	now, err := after.CSV()
	if err != nil {
		t.Fatal(err)
	}
	if !now.DecimalComma || now.Row(2)[1] == want[1] || !slices.Equal(csv.Row(2), want) {
		t.Errorf("edited CSV: %q, decimal comma %t", now.Row(2), now.DecimalComma)
	}
	if got, err := costs(t).CSV(); err != nil || got != nil {
		t.Errorf("Excel: %v %v", got, err)
	}
}

func TestVisibleOnly(t *testing.T) {
	w := run(t, costs(t), "chart", "add", "Costs!A1:B4", "--at", "Costs!F1", "--title", "Prices").After
	b, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	const yes = `<c:plotVisOnly val="1"/>`
	for _, test := range []struct {
		flag, version string
		want          bool
	}{
		{yes, "12.0", true},
		{`<c:plotVisOnly/>`, "12.0", true},
		{`<c:plotVisOnly val="false"/>`, "16.0", false},
		{"", "16.0", true},
		{"", "12.0", false},
	} {
		data := editPart(t, b, "xl/charts/chart1.xml", func(s string) string { return strings.Replace(s, yes, test.flag, 1) })
		data = editPart(t, data, "docProps/app.xml", func(string) string { return "<Properties><AppVersion>" + test.version + "</AppVersion></Properties>" })
		book, err := Open("Costs.xlsx", data)
		if err != nil {
			t.Fatal(err)
		}
		v, err := book.View("Costs")
		if err != nil || len(v.Charts) != 1 {
			t.Fatalf("chart: %v %v", v, err)
		}
		if v.Charts[0].VisibleOnly != test.want {
			t.Errorf("%q in %s: visible only %t", test.flag, test.version, v.Charts[0].VisibleOnly)
		}
	}
}
