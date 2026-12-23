package fuzz

import (
	"archive/zip"
	"bytes"
	"io"
	"math/rand/v2"
	"os"
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
)

// tableBook is a workbook with the table Sales at A1:C3 (Item, Price, Amount,
// which is calculated) and what else is said, as reachBook says it.
func tableBook(cells map[string]string, rg string, columns []string, calc string, extra ...string) *grid.Workbook {
	wb := reachBook(cells, extra...)
	r, _ := grid.ParseRange(rg)
	calcs := make([]string, len(columns))
	for i, c := range columns {
		if c == "Amount" {
			calcs[i] = calc
		}
	}
	s := wb.Sheet("Data")
	s.Tables = append(s.Tables, grid.NamedTable{Name: "Sales", Range: r, Columns: columns, Calculated: calcs})
	return wb
}

// TestTables: the model of what edits do to tables and names passes what
// Excel does, and refuses what it does not.
func TestTables(t *testing.T) {
	type m = map[string]string
	with := func(extra m) m {
		out := m{"Data!A1": "'Item", "Data!B1": "'Price", "Data!C1": "'Amount", "Data!A2": "'a", "Data!B2": "2", "Data!C2": "=B2*2|4", "Data!A3": "'b", "Data!B3": "3", "Data!C3": "=B3*2|6"}
		for k, v := range extra {
			if v == "" {
				delete(out, k)
			} else {
				out[k] = v
			}
		}
		return out
	}
	set := func(args ...string) Edit { return Edit{Class: "set", Args: append([]string{"set", FileArg}, args...)} }
	cols := []string{"Item", "Price", "Amount"}
	name := func(args ...string) Edit {
		return Edit{Class: "name", Args: append([]string{"name", FileArg}, args...)}
	}
	for _, tc := range []struct {
		name          string
		before, after m
		rg            string // the table after; A1:C3 before
		cols          []string
		calc          string // the calculated formula after
		names, now    []string
		edit          Edit
		wantErr       string
	}{
		{name: "a row typed below joins", before: with(m{"Data!E1": "=SUM(B2:B3)|5"}), edit: set("Data!A4", "c", "Data!B4", "4"), rg: "A1:C4",
			after: with(m{"Data!A4": "'c", "Data!B4": "4", "Data!C4": "=B4*2|8", "Data!E1": "=SUM(B2:B4)|9"})},
		{name: "rows typed below in two lines of a batch join one after the other", before: with(nil),
			edit: Edit{Class: "do", Args: []string{"do", FileArg}, Stdin: "set Data!A4 c Data!B4 4\nset Data!A5 d Data!B5 5\n"}, rg: "A1:C5",
			after: with(m{"Data!A4": "'c", "Data!B4": "4", "Data!C4": "=B4*2|8", "Data!A5": "'d", "Data!B5": "5", "Data!C5": "=B5*2|10"})},
		{name: "a row typed below, cleared in the next line", before: with(nil),
			edit: Edit{Class: "do", Args: []string{"do", FileArg}, Stdin: "set Data!A4 c\nclear Data!A4:C4\n"}, after: with(nil), wantErr: "Sales"},
		{name: "a row appended", before: with(nil), rg: "A1:C4",
			edit:  Edit{Class: "append", Args: []string{"write", FileArg, "Data", "--append", "--from", "tsv"}, Stdin: "c\t4\n"},
			after: with(m{"Data!A4": "'c", "Data!B4": "4", "Data!C4": "=B4*2|8"})},
		{name: "a row appended, its formula not filled", before: with(nil), rg: "A1:C4",
			edit:  Edit{Class: "append", Args: []string{"write", FileArg, "Data", "--append", "--from", "tsv"}, Stdin: "c\t4\n"},
			after: with(m{"Data!A4": "'c", "Data!B4": "4"}), wantErr: "Data!C4"},
		{name: "rows gone from a whole column", before: with(m{"Data!F9": "5", "Data!H1": "=SUM(F:F)|5"}),
			edit: Edit{Class: "rows-delete", Args: []string{"rows", "delete", FileArg, "Data!9"}}, after: with(m{"Data!H1": "=SUM(F:F)|0"})},
		{name: "a row typed below is left out", before: with(nil), edit: set("Data!A4", "c"), after: with(m{"Data!A4": "'c"}), wantErr: "Data!C4"},
		{name: "its calculated column is not filled", before: with(nil), edit: set("Data!A4", "c"), rg: "A1:C4", after: with(m{"Data!A4": "'c"}), wantErr: "Data!C4"},
		{name: "a calculated column filled with another row's", before: with(nil), edit: set("Data!A4", "c"), rg: "A1:C4",
			after: with(m{"Data!A4": "'c", "Data!C4": "=B3*2|6"}), wantErr: "Data!C4"},
		{name: "a total below does not join", before: with(nil), edit: set("Data!B4", "=SUM(B2:B3)"), after: with(m{"Data!B4": "=SUM(B2:B3)|5"})},
		{name: "a name does not grow", before: with(nil), names: []string{"Prices=Data!$B$2:$B$3"}, now: []string{"Prices=Data!$B$2:$B$4"},
			edit: set("Data!A4", "c"), rg: "A1:C4", after: with(m{"Data!A4": "'c", "Data!C4": "=B4*2|0"}), wantErr: "the defined name Prices"},
		{name: "a header typed beside joins", before: with(nil), edit: set("Data!D1", "Net"), rg: "A1:D3", cols: []string{"Item", "Price", "Amount", "Net"},
			after: with(m{"Data!D1": "'Net"})},
		{name: "a column deleted", before: with(m{"Data!E2": "=SUM(Sales[Price])|5", "Data!F1": "7"}), edit: Edit{Class: "table-col", Args: []string{"cols", "delete", FileArg, "Sales[Price]"}},
			rg: "A1:B3", cols: []string{"Item", "Amount"}, calc: "#REF!*2",
			after: m{"Data!A1": "'Item", "Data!B1": "'Amount", "Data!A2": "'a", "Data!B2": "=#REF!*2|0", "Data!A3": "'b", "Data!B3": "=#REF!*2|0", "Data!D2": "=SUM(#REF!)|0", "Data!E1": "7"}},
		{name: "a column deleted, a cell beside left", before: with(m{"Data!F1": "7"}), edit: Edit{Class: "table-col", Args: []string{"cols", "delete", FileArg, "Sales[Price]"}},
			rg: "A1:B3", cols: []string{"Item", "Amount"}, calc: "#REF!*2",
			after: m{"Data!A1": "'Item", "Data!B1": "'Amount", "Data!A2": "'a", "Data!B2": "=#REF!*2|0", "Data!A3": "'b", "Data!B3": "=#REF!*2|0", "Data!F1": "7"}, wantErr: "Data!E1"},
		{name: "a row at its top: whole ranges take it in, names do not", before: with(m{"Data!H1": "=SUM(B2:B3)|5", "Data!I1": "=SUM(B2:B9)|5", "Data!J1": "=SUM($B$2:B3)|5", "Data!K1": "=SUM(Prices)|5"}),
			names: []string{"Prices=Data!$B$2:$B$3"}, now: []string{"Prices=Data!$B$3:$B$4"}, edit: Edit{Class: "rows-insert", Args: []string{"rows", "insert", FileArg, "Data!2"}}, rg: "A1:C4",
			after: with(m{"Data!A2": "", "Data!B2": "", "Data!C2": "=B2*2|0", "Data!A3": "'a", "Data!B3": "2", "Data!C3": "=B3*2|4", "Data!A4": "'b", "Data!B4": "3", "Data!C4": "=B4*2|6", "Data!H1": "=SUM(B2:B4)|5", "Data!I1": "=SUM(B3:B10)|5", "Data!J1": "=SUM($B$3:B4)|5", "Data!K1": "=SUM(Prices)|5"})},
		{name: "a row at its top a whole range leaves out", before: with(m{"Data!H1": "=SUM(B2:B3)|5"}), edit: Edit{Class: "rows-insert", Args: []string{"rows", "insert", FileArg, "Data!2"}}, rg: "A1:C4",
			after: with(m{"Data!A2": "", "Data!B2": "", "Data!C2": "=B2*2|0", "Data!A3": "'a", "Data!B3": "2", "Data!C3": "=B3*2|4", "Data!A4": "'b", "Data!B4": "3", "Data!C4": "=B4*2|6", "Data!H1": "=SUM(B3:B4)|5"}), wantErr: "=SUM(B2:B4)"},
		{name: "a stale calculated formula", before: with(nil), edit: Edit{Class: "rows-insert", Args: []string{"rows", "insert", FileArg, "Data!1"}}, rg: "A2:C4", calc: "B2*2",
			after: m{"Data!A2": "'Item", "Data!B2": "'Price", "Data!C2": "'Amount", "Data!A3": "'a", "Data!B3": "2", "Data!C3": "=B3*2|4", "Data!A4": "'b", "Data!B4": "3", "Data!C4": "=B4*2|6"}, wantErr: "calculated by"},
		{name: "a name renamed", before: with(m{"Data!E1": "=MAX(Rate)|2"}), names: []string{"Rate=Data!$B$2"}, now: []string{"Tax=Data!$B$2"},
			edit: name("--rename", "Rate", "Tax"), after: with(m{"Data!E1": "=MAX(Tax)|2"})},
		{name: "a name renamed, a formula left", before: with(m{"Data!E1": "=MAX(Rate)|2"}), names: []string{"Rate=Data!$B$2"}, now: []string{"Tax=Data!$B$2"},
			edit: name("--rename", "Rate", "Tax"), after: with(m{"Data!E1": "=MAX(Rate)|2"}), wantErr: "Data!E1"},
		{name: "a name renamed, a value changed", before: with(m{"Data!E1": "=MAX(Rate)|2"}), names: []string{"Rate=Data!$B$2"}, now: []string{"Tax=Data!$B$2"},
			edit: name("--rename", "Rate", "Tax"), after: with(m{"Data!E1": "=MAX(Tax)|3"}), wantErr: "Data!E1"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			before := tableBook(tc.before, "A1:C3", cols, "B2*2", tc.names...)
			rg, now, names, calc := tc.rg, tc.cols, tc.now, tc.calc
			if rg == "" {
				rg = "A1:C3"
			}
			if now == nil {
				now = cols
			}
			if names == nil {
				names = tc.names
			}
			if calc == "" {
				calc = "B2*2"
			}
			after := tableBook(tc.after, rg, now, calc, names...)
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

// TestStructured: references by name, as Excel and XlsxWriter write them.
func TestStructured(t *testing.T) {
	for _, tc := range []struct{ f, own, want string }{
		{"SUM(Sales[Price])", "", "Sales:Price"},
		{"Sales[[#This Row],[Unit price]]*2", "", "Sales:Unit price:row"},
		{"[[#This Row],Qty]*[[#This Row],[Unit price]]", "Sales", "Sales:Qty:row Sales:Unit price:row"},
		{"[@Qty]+[@[Unit price]]", "Sales", "Sales:Qty:row Sales:Unit price:row"},
		{"[[#This Row],Qty]", "", ""},
		{`N("x")+SUM(Sales[SAY "HI"])`, "", `Sales:SAY "HI"`},
		{"SUM(Sales[[#Data],[A]:[C]])", "", "Sales:A,C"},
	} {
		var got []string
		for _, g := range structured(stringsOut(tc.f), tc.own) {
			s := g.table + ":" + strings.Join(g.columns, ",")
			if g.thisRow {
				s += ":row"
			}
			got = append(got, s)
		}
		if s := strings.Join(got, " "); s != tc.want {
			t.Errorf("structured(%q) in %q = %q, want %q", tc.f, tc.own, s, tc.want)
		}
	}
	if got := refsOf("SUM(T[Q1])+B2"); len(got) != 1 || got[0].span().String() != "B2" {
		t.Errorf("a column named Q1 reads as a cell: %v", got)
	}
}

// TestLooks: the model of styles gives new lines and cells their neighbours'
// look, and refuses files that do not.
func TestLooks(t *testing.T) {
	money := look{num: "0.00", font: "b", border: [4]string{0: "thin", 3: "thin"}}
	between := look{num: "0.00", font: "b", border: [4]string{0: "thin"}} // the row below has no bottom border
	other := look{num: "0.00", border: [4]string{0: "thin"}}
	book := func(put map[[2]int]look, cols map[int]look, widths map[int]string) map[string]*sheetLook {
		s := newSheetLook()
		for p, l := range put {
			s.put(p[0], p[1], lookOf{look: l})
		}
		for c, l := range cols {
			s.cols[c] = lookOf{look: l}
		}
		s.c2 = max(s.c2, 3)
		for c, w := range widths {
			s.widths[c] = w
		}
		return map[string]*sheetLook{"data": s}
	}
	before := func() map[string]*sheetLook {
		return book(map[[2]int]look{{2, 1}: money, {3, 1}: other}, nil, map[int]string{1: "20.00"})
	}
	names := map[string]string{"data": "Data"}
	for _, tc := range []struct {
		name string
		edit func(l *looks)
		got  map[string]*sheetLook
		want string
	}{
		{"a row takes the look above it, with the borders both rows have", func(l *looks) { l.insert("data", false, 3, 1) },
			book(map[[2]int]look{{2, 1}: money, {3, 1}: between, {4, 1}: other}, nil, map[int]string{1: "20.00"}), ""},
		{"a row left plain", func(l *looks) { l.insert("data", false, 3, 1) },
			book(map[[2]int]look{{2, 1}: money, {4, 1}: other}, nil, map[int]string{1: "20.00"}), "Data!A3"},
		{"a row with a border of one row alone", func(l *looks) { l.insert("data", false, 3, 1) },
			book(map[[2]int]look{{2, 1}: money, {3, 1}: money, {4, 1}: other}, nil, map[int]string{1: "20.00"}), "Data!A3"},
		{"a column takes the width before it", func(l *looks) { l.insert("data", true, 2, 1) },
			book(map[[2]int]look{{2, 1}: money, {3, 1}: other, {2, 2}: {num: "0.00", font: "b"}, {3, 2}: {num: "0.00"}}, nil, map[int]string{1: "20.00", 2: "20.00"}), ""},
		{"a column without it", func(l *looks) { l.insert("data", true, 2, 1) },
			book(map[[2]int]look{{2, 1}: money, {3, 1}: other, {2, 2}: {num: "0.00", font: "b"}, {3, 2}: {num: "0.00"}}, nil, map[int]string{1: "20.00"}), "column B"},
		{"a cell elsewhere loses its look", func(l *looks) {},
			book(map[[2]int]look{{2, 1}: money}, nil, map[int]string{1: "20.00"}), "Data!A3"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			l := newLooks(before())
			tc.edit(l)
			got := l.check(tc.got, names)
			if tc.want == "" && got != "" || tc.want != "" && !strings.Contains(got, tc.want) {
				t.Errorf("the model says %q, want it to say %q", got, tc.want)
			}
		})
	}
	// A format someone chose keeps a date typed over it, one Excel hands out
	// itself gives way to it; a plain number keeps any.
	for _, tc := range []struct{ num, typed, family string }{
		{"$#,##0.00", "12.5", ""}, {"$#,##0.00", "2026-07-01", ""}, {"0.00", "$5", ""}, {"yyyy-mm-dd", "14:30", ""}, {"yyyy-mm-dd", "5%", ""},
		{"mm-dd-yy", "2026-07-01 14:30", ""}, {"mm-dd-yy", "14:30", "date"}, {"0%", "2026-07-01", "date"}, {"0%", "1,234", ""},
		{"$#,##0_);($#,##0)", "$5", ""}, {accounting[3], "$5", "currency"}, {"", "$5", "currency"},
		{"0.00", "5%", "percent"}, // held back
	} {
		cur := lookOf{look: look{num: tc.num}}
		want := cur
		if tc.family != "" {
			want = lookOf{family: tc.family}
		}
		if got := typedLook(cur, input.Parse(tc.typed, false)); got != want {
			t.Errorf("%s typed under %s is %+v, want %+v", tc.typed, tc.num, got, want)
		}
	}
}

// TestTableParts: the table invariant passes the files of the pool, and
// refuses each thing Excel repairs.
func TestTableParts(t *testing.T) {
	data, err := undressed(nil, tableFile)
	if err != nil {
		t.Fatal(err)
	}
	past, err := undressed(nil, pastFile)
	if err != nil {
		t.Fatal(err)
	}
	judge := func(data []byte) string {
		_, cells := inspect(data)
		return checkTableParts(data, cells)
	}
	for _, w := range append(loadPool(t), Workbook{tableFile, data}, Workbook{pastFile, past}) {
		if msg := judge(w.Data); msg != "" {
			t.Errorf("%s: %s", w.Name, msg)
		}
	}
	const part, sheet = "xl/tables/table1.xml", "xl/worksheets/sheet1.xml"
	for _, tc := range []struct{ name, part, old, new, want string }{
		{"the count", part, `count="5"`, `count="4"`, `count="4"`},
		{"a column lost", part, `<tableColumn id="2" name="Qty"/>`, "", "lists 4"},
		{"an id twice", part, `id="3" name`, `id="2" name`, `the id "2"`},
		{"a name twice, in another case", part, `name="Qty"`, `name="ITEM"`, "there twice"},
		{"a header of another name", part, `name="Item"`, `name="Thing"`, "holds \"Item\""},
		{"the filter short", part, `<autoFilter ref="B2:F6"`, `<autoFilter ref="B2:F5"`, "its filter"},
		{"the filter wide", part, `<autoFilter ref="B2:F6"`, `<autoFilter ref="B2:G6"`, "its filter"},
		{"a formula of a column that is not there", part, "[[#This Row],Qty]*", "[[#This Row],Gone]*", `the column "Gone"`},
		{"a cell of a table that is not there", sheet, "Orders[Amount]", "Older[Amount]", "the table Older"},
		{"a formula dead where the cells' are not", part, "[[#This Row],Qty]*", "#REF!*", "none of its 4 formulas"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			bad := rezip(t, data, func(name, text string) string {
				if name != tc.part {
					return text
				}
				if !strings.Contains(text, tc.old) {
					t.Fatalf("%s has no %s", name, tc.old)
				}
				return strings.Replace(text, tc.old, tc.new, 1)
			})
			if msg := judge(bad); !strings.Contains(msg, tc.want) {
				t.Errorf("says %q, want it to say %q", msg, tc.want)
			}
		})
	}
}

// rezip is a package with its parts changed.
func rezip(t *testing.T, data []byte, change func(name, text string) string) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, zf := range zr.File {
		r, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			t.Fatal(err)
		}
		w, err := zw.Create(zf.Name)
		if err != nil {
			t.Fatal(err)
		}
		io.WriteString(w, change(zf.Name, string(b)))
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// TestStructureEdits: the edits of the structure sequences are ones the model
// reads, of each class, and a seed styles a workbook the same each time.
func TestStructureEdits(t *testing.T) {
	pool := loadPool(t)
	made := map[string]int{}
	draws := 40
	if raceOn {
		draws = 8
	}
	for i := range uint64(20) {
		w, err := Start(pool, SequenceSeed(1, StructureFrom+int(i)))
		if err != nil {
			t.Fatal(err)
		}
		if (i%10 == 2) != (w.Name == tableFile) || (i%10 == 7) != (w.Name == pastFile) {
			t.Errorf("sequence %d starts from %s", i, w.Name)
		}
		wb, err := readBytes(w.Data)
		if err != nil {
			t.Fatal(err)
		}
		rng := rand.New(rand.NewPCG(i, 43))
		for range draws {
			e := generateStructure(rng, wb)
			mo := newModel(wb)
			mo.r = newReach(wb)
			mo.apply(e)
			made[e.Class]++
			unjudged := slices.ContainsFunc([]string{"no column", "naming a column", "is a guess", "is not known"}, func(why string) bool { return strings.Contains(mo.why, why) })
			if mo.why != "" && !unjudged {
				t.Errorf("%s: the model cannot read %s: %s", w.Name, e, mo.why)
			}
			if strings.Contains(e.String(), "_x005F_x0041_") {
				t.Errorf("%s types what known.txt's bug escape loses", e)
			}
		}
	}
	for _, c := range StructClasses {
		if made[c.Name] < 10*draws/40 {
			t.Errorf("%d edits of the class %s", made[c.Name], c.Name)
		}
	}
	a, err := dress(pool[0].Data, 5)
	if err != nil {
		t.Fatal(err)
	}
	b, err := dress(pool[0].Data, 5)
	if err != nil || !bytes.Equal(a, b) {
		t.Errorf("one seed styles a workbook two ways (%v)", err)
	}
	for _, name := range []string{"make.py", "make_past.py"} {
		if _, err := os.Stat("testdata/structure/" + name); err != nil {
			t.Error(err)
		}
	}
}

// TestInherited: what a cell typed below a plain range takes, as measured in
// desktop Excel (docs/excel-findings.md, "Typed below a plain range").
func TestInherited(t *testing.T) {
	thin := [4]string{"thin", "thin", "thin", "thin"}
	a := look{num: "0.000", fill: "E2EFDA", border: thin}
	bare := look{num: "0.000", fill: "E2EFDA"}
	b := look{num: "0.000", font: "b"}
	x := look{num: "0%"}
	for _, tc := range []struct {
		name  string
		above []look // from the top, under a header
		typed string
		want  look
	}{
		{"two rows", []look{a, a}, "9", look{}},
		{"three rows", []look{a, a, a}, "9", bare},
		{"the last three", []look{x, x, a, a, a}, "9", bare},
		{"four rows", []look{a, a, a, a}, "9", bare},
		{"five rows", []look{a, a, a, a, a}, "9", look{num: "0.000", fill: "E2EFDA", border: [4]string{"thin", "thin"}}},
		{"five rows, one without borders", []look{a, a, bare, a, a}, "9", bare},
		{"four of the last five", []look{a, a, x, a, a}, "9", bare},
		{"four, but not the one above", []look{a, a, a, a, x}, "9", look{}},
		{"alternating", []look{a, x, a, x, a}, "9", look{}},
		{"borders of one row", []look{a, bare, a}, "9", bare},
		{"the number format alone", []look{a, b, a}, "9", look{num: "0.000"}},
		{"a total", []look{a, a, a}, "=SUM(B2:B4)", look{num: "0.000"}},
	} {
		cells := map[string]string{"Data!B1": "'Price"}
		s := newSheetLook()
		for i, l := range tc.above {
			cells["Data!"+grid.CellName(i+2, 2)] = "1"
			s.put(i+2, 2, lookOf{look: l})
		}
		rc := newReach(reachBook(cells))
		l := newLooks(map[string]*sheetLook{"data": s})
		r := len(tc.above) + 2
		l.set(rc, "data", r, 2, input.Parse(tc.typed, false))
		if got := l.sheet("data").at(r, 2); got != (lookOf{look: tc.want}) {
			t.Errorf("%s: the cell typed takes [%s], want [%s]", tc.name, got.look, tc.want)
		}
	}
}

// TestAppended: what a row write --append adds below a plain range takes, and
// one typed below in a batch after lines moved there.
func TestAppended(t *testing.T) {
	thin := [4]string{"thin", "thin", "thin", "thin"}
	a := look{num: "0.000", fill: "E2EFDA", border: thin}
	top := look{num: "0.000", fill: "E2EFDA", border: [4]string{"thin", "thin", "thin"}}
	x := look{num: "0%"}
	sides := look{num: "0.000", fill: "E2EFDA", border: [4]string{"thin", "thin"}}
	add := Edit{Class: "append", Args: []string{"write", FileArg, "Data", "--append", "--from", "tsv"}, Stdin: "z\t9\n"}
	batch := Edit{Class: "do", Args: []string{"do", FileArg}, Stdin: "rows insert Data!1 -n 3\nset Data!B10 9\n"}
	for _, tc := range []struct {
		name  string
		above []look // of column B from the top, under a header
		blank []int  // the rows of them with nothing in B
		edit  Edit
		at    int
		want  look
	}{
		{"one row", []look{a}, nil, add, 3, a},
		{"two rows, the borders both have", []look{a, top}, nil, add, 4, top},
		{"two rows apart", []look{a, x}, nil, add, 4, look{}},
		{"three rows", []look{x, a, a, a}, nil, add, 6, a},
		{"past a blank cell without a look", []look{a, a, {}}, []int{4}, add, 5, a},
		{"a blank cell with a look counts", []look{a, a, x}, []int{4}, add, 5, look{}},
		{"after lines moved in the batch", []look{a, a, a, a, a}, nil, batch, 10, sides},
	} {
		cells := map[string]string{"Data!A1": "'Item", "Data!B1": "'Price"}
		s := newSheetLook()
		for i, l := range tc.above {
			cells["Data!"+grid.CellName(i+2, 1)] = "'i"
			if !slices.Contains(tc.blank, i+2) {
				cells["Data!"+grid.CellName(i+2, 2)] = "1"
			}
			s.put(i+2, 2, lookOf{look: l})
		}
		wb := reachBook(cells)
		mo := newModel(wb)
		mo.r = newReach(wb)
		mo.looks = newLooks(map[string]*sheetLook{"data": s})
		mo.apply(tc.edit)
		if mo.why != "" {
			t.Errorf("%s: %s", tc.name, mo.why)
		}
		if got := mo.looks.sheet("data").at(tc.at, 2); got != (lookOf{look: tc.want}) {
			t.Errorf("%s: the new cell takes [%s] (unsure %v), want [%s]", tc.name, got.look, got.unsure, tc.want)
		}
	}
}
