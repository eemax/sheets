package fuzz

import (
	"maps"
	"math/rand/v2"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// TestMade: the model of tables made, resized, renamed, totalled and removed
// passes what Excel does, and refuses files that slip from it.
func TestMade(t *testing.T) {
	type m = map[string]string
	base := m{"Data!A1": "'Item", "Data!B1": "'Price", "Data!C1": "'Amount", "Data!A2": "'a", "Data!B2": "2", "Data!C2": "=B2*2|4", "Data!A3": "'b", "Data!B3": "3", "Data!C3": "=B3*2|6",
		"Data!E1": "=SUM(Sales[Price])|5", "Data!E2": "=SUM(B2:B3)|5"}
	with := func(extra m) m {
		out := maps.Clone(base)
		for k, v := range extra {
			if out[k] = v; v == "" {
				delete(out, k)
			}
		}
		return out
	}
	table := func(args ...string) Edit {
		return Edit{Class: "table-" + args[0], Args: append([]string{"table", args[0], FileArg}, args[1:]...)}
	}
	cols := []string{"Item", "Price", "Amount"}
	grown := m{"Data!C4": "=B4*2|0", "Data!E2": "=SUM(B2:B4)|5"}
	for _, tc := range []struct {
		name    string
		after   m
		rg      string // the table after
		change  func(t *grid.NamedTable, s *grid.Sheet)
		edit    Edit
		wantErr string
	}{
		{name: "renamed", edit: table("rename", "Sales", "Orders"), after: with(m{"Data!E1": "=SUM(Orders[Price])|5"}), change: func(t *grid.NamedTable, _ *grid.Sheet) { t.Name = "Orders" }},
		{name: "renamed, a formula left", edit: table("rename", "Sales", "Orders"), after: with(nil), change: func(t *grid.NamedTable, _ *grid.Sheet) { t.Name = "Orders" }, wantErr: "Data!E1"},
		{name: "renamed, the table left", edit: table("rename", "Sales", "Orders"), after: with(m{"Data!E1": "=SUM(Orders[Price])|5"}), wantErr: "Orders"},
		{name: "larger", edit: table("resize", "Sales", "A1:C4"), rg: "A1:C4", after: with(grown)},
		{name: "larger, a range left", edit: table("resize", "Sales", "A1:C4"), rg: "A1:C4", after: with(m{"Data!C4": "=B4*2|0"}), wantErr: "Data!E2"},
		{name: "larger, its column not filled", edit: table("resize", "Sales", "A1:C4"), rg: "A1:C4", after: with(m{"Data!E2": "=SUM(B2:B4)|5"}), wantErr: "Data!C4"},
		{name: "larger, a cell lost", edit: table("resize", "Sales", "A1:C4"), rg: "A1:C4", after: with(m{"Data!C4": "=B4*2|0", "Data!E2": "=SUM(B2:B4)|5", "Data!A3": ""}), wantErr: "Data!A3"},
		{name: "a range again", edit: table("remove", "Sales"), after: with(m{"Data!E1": "=SUM(Data!$B$2:$B$3)|5"}), change: func(_ *grid.NamedTable, s *grid.Sheet) { s.Tables = nil }},
		{name: "a range again, a value changed", edit: table("remove", "Sales"), after: with(m{"Data!E1": "=SUM(Data!$B$2:$B$3)|6"}), change: func(_ *grid.NamedTable, s *grid.Sheet) { s.Tables = nil }, wantErr: "Data!E1"},
		{name: "a range again, a formula left", edit: table("remove", "Sales"), after: with(nil), change: func(_ *grid.NamedTable, s *grid.Sheet) { s.Tables = nil }, wantErr: "Data!E1"},
		{name: "a range again, the table left", edit: table("remove", "Sales"), after: with(m{"Data!E1": "=SUM(Data!$B$2:$B$3)|5"}), wantErr: "Sales"},
		{name: "a total", edit: table("total", "Sales", "Price=sum"), rg: "A1:C4", after: with(m{"Data!A4": "'Total", "Data!B4": "=SUBTOTAL(109,Sales[Price])|5"}), change: func(t *grid.NamedTable, _ *grid.Sheet) { t.Totals = 1 }},
		{name: "a total of another column", edit: table("total", "Sales", "Price=sum"), rg: "A1:C4", after: with(m{"Data!A4": "'Total", "Data!B4": "=SUBTOTAL(109,Sales[Amount])|10"}), change: func(t *grid.NamedTable, _ *grid.Sheet) { t.Totals = 1 }, wantErr: "the total row of table Sales"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			before := tableBook(base, "A1:C3", cols, "B2*2")
			if tc.rg == "" {
				tc.rg = "A1:C3"
			}
			after := tableBook(tc.after, tc.rg, cols, "B2*2")
			if s := after.Sheet("Data"); tc.change != nil {
				tc.change(&s.Tables[0], s)
			}
			mo := newModel(before)
			mo.r = newReach(before)
			mo.apply(tc.edit)
			if mo.why != "" {
				t.Fatalf("the model cannot read the edit: %s", mo.why)
			}
			got := mo.check(after)
			if got == "" {
				got = mo.reached(after)
			}
			if tc.wantErr == "" && got != "" || tc.wantErr != "" && !strings.Contains(got, tc.wantErr) {
				t.Errorf("the model says %q, want it to say %q", got, tc.wantErr)
			}
		})
	}
}

// TestOutline: groups, as Excel folds, opens and shifts them
// (internal/cli/testdata/excel-edits/group-*).
func TestOutline(t *testing.T) {
	in, hid, mark := lineAt{level: 1}, lineAt{level: 1, hidden: true}, lineAt{folded: true}
	two, twoHid := lineAt{level: 2}, lineAt{level: 2, hidden: true}
	type l = map[int]lineAt
	for _, tc := range []struct {
		name      string
		was, want l
		before    bool
		do        func(o *outline)
	}{
		{name: "fold", was: l{3: in, 4: in}, want: l{3: hid, 4: hid, 5: mark}, do: func(o *outline) { o.fold(3, 3, true) }},
		{name: "fold by its button", was: l{3: in, 4: in}, want: l{3: hid, 4: hid, 5: mark}, do: func(o *outline) { o.fold(5, 5, true) }},
		{name: "fold, summed above", before: true, was: l{3: in, 4: in}, want: l{2: mark, 3: hid, 4: hid}, do: func(o *outline) { o.fold(4, 4, true) }},
		{name: "unfold", was: l{3: hid, 4: hid, 5: mark}, want: l{3: in, 4: in}, do: func(o *outline) { o.fold(3, 4, false) }},
		{name: "a folded group within stays so", was: l{2: hid, 3: twoHid, 4: {1, true, true}, 5: mark}, want: l{2: in, 3: twoHid, 4: {1, false, true}}, do: func(o *outline) { o.fold(2, 4, false) }},
		{name: "a line put in a folded group", was: l{3: hid, 4: hid, 5: mark}, want: l{3: hid, 4: in, 5: hid}, do: func(o *outline) { o.insert(4, 1) }},
		{name: "a line put in below a deeper one", was: l{3: two, 4: in}, want: l{3: two, 4: two, 5: in}, do: func(o *outline) { o.insert(4, 1) }},
		{name: "the marked line deleted", was: l{3: hid, 4: hid, 5: mark}, want: l{3: hid, 4: hid, 5: mark}, do: func(o *outline) { o.delete(5, 5, o.passes(5, 5)) }},
		{name: "the group and its mark deleted", was: l{3: hid, 4: hid, 5: mark}, want: l{}, do: func(o *outline) { o.delete(3, 5, o.passes(3, 5)) }},
	} {
		o := outline{lines: maps.Clone(tc.was), before: tc.before}
		tc.do(&o)
		if msg := (outline{lines: tc.want, before: tc.before}).differs(o, false); msg != "" {
			t.Errorf("%s: %s", tc.name, msg)
		}
	}
	if (outline{lines: l{3: in}}).differs(outline{lines: l{3: hid}}, false) == "" {
		t.Error("a line hidden passes for one shown")
	}
}

// TestMadeEdits: the edits of the sequences from MadeFrom on are ones the model
// reads, of each class, copies of sheets with a table among them.
func TestMadeEdits(t *testing.T) {
	pool := loadPool(t)
	made, copies := map[string]int{}, 0
	draws := 40
	if raceOn {
		draws = 8
	}
	for i := range uint64(20) {
		seed := SequenceSeed(1, MadeFrom+int(i))
		if !making(seed) || making(SequenceSeed(1, StructureFrom+int(i))) {
			t.Fatalf("sequence %d", seed)
		}
		w, err := Start(pool, seed)
		if err != nil {
			t.Fatal(err)
		}
		wb, err := readBytes(w.Data)
		if err != nil {
			t.Fatal(err)
		}
		if i%2 == 1 { // with a group, for what works on one
			s := wb.Sheets[0]
			s.Outline.Rows = []grid.Level{{From: 2, To: 4, Level: 1}}
		}
		rng := rand.New(rand.NewPCG(i, 47))
		for range draws {
			e := generateMade(rng, wb)
			made[e.Class]++
			if e.Class == "sheet-copy" && len(wb.Sheet(e.Args[3]).Tables) > 0 {
				copies++
			}
			mo := newModel(wb)
			mo.r = newReach(wb)
			mo.apply(e)
			// Edits sheets refuses, and what the model says it does not judge.
			if mo.why != "" && !slices.ContainsFunc(unread, func(why string) bool { return strings.Contains(mo.why, why) }) {
				t.Errorf("%s: the model cannot read %s: %s", w.Name, e, mo.why)
			}
		}
	}
	for _, c := range MadeClasses {
		if made[c.Name] < 4*draws/40 {
			t.Errorf("%d edits of the class %s", made[c.Name], c.Name)
		}
	}
	if copies < 5*draws/40 {
		t.Errorf("%d copies of a sheet with a table", copies)
	}
}

var unread = []string{"no column", "naming a column", "is a guess", "is not known", "refuse", "no table", "no group", "has none", "is not modelled", "no name"}
