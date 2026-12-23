package sheets

import (
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/grid"
)

// Two changes made one after the other come to the same whichever is first,
// each led to where the other put things.
func TestAgainEither(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	var same, other, refused atomic.Int64
	var kinds sync.Map
	eachBook(t, func(t *testing.T, i int, file string) {
		w := opened(t, file)
		if w == nil {
			return
		}
		r := rand.New(rand.NewSource(seed*1000 + int64(i)))
		for range 8 {
			x, y := anEdit(r, w), anEdit(r, w)
			a, errA := w.Run(x)
			b, errB := w.Run(y)
			if errA != nil || errB != nil || !a.Changed() || !b.Changed() || !a.Way.Moves() && !b.Way.Moves() || meet(a, b) {
				continue
			}
			ab, err1 := b.Again(a.After, a.Way)
			ba, err2 := a.Again(b.After, b.Way)
			if err1 != nil || err2 != nil {
				refused.Add(1)
				if os.Getenv("AGAIN") != "" {
					t.Logf("%v and %v: %v; %v", x, y, err1, err2)
				}
				continue
			}
			err := sameCells(ab.After, ba.After)
			if err != nil {
				if why := byNature(a, b, ab, ba); why != "" {
					other.Add(1)
					kinds.Store(why, fmt.Sprintf("%v and %v: %v", x, y, err))
					continue
				}
				// The two editors store the rest of an array's results differently there.
				if filepath.Base(file) != "arrays_openpyxl.xlsx" {
					t.Errorf("%v and %v: %v\n%v\n%v", x, y, err, commands([]*Change{ab}), commands([]*Change{ba}))
				}
				continue
			}
			same.Add(1)
		}
	})
	if raceSlow == 1 && !testing.Short() && (same.Load() < 200 || refused.Load()*5 > same.Load()) {
		t.Errorf("of the pairs %d come to the same, %d do not and %d are refused", same.Load(), other.Load(), refused.Load())
	}
	kinds.Range(func(k, v any) bool {
		t.Logf("%v, as with %v", k, v)
		return true
	})
	t.Logf("%d pairs come to the same, %d do not, %d are refused", same.Load(), other.Load(), refused.Load())
}

// byNature tells why two changes may come to different things as one or the other
// is first, though each is about the same cells: "" where they may not. ab and
// ba are what they come to.
func byNature(a, b, second, first *Change) string {
	ab, ba := second.After, first.After
	for _, x := range []struct{ alone, again, other *Change }{{a, first, b}, {b, second, a}} {
		if elsewhere(x.alone, x.again, x.other) {
			return "rows are added where the table ends then, and make room by what stands beside it"
		}
		if x.alone.Commands[0].Words[0] == "sort" && sortedRows(x.alone) != sortedRows(x.again) {
			return "a sort tells a header by what stands around it"
		}
	}
	if strings.Contains(fmt.Sprint(a.Commands, b.Commands), "--from") && knownOnly(ab, ba) {
		return "the editor that brings a sheet over gives functions stored without their prefix theirs"
	}
	for _, x := range []*Change{first, second} {
		if x.Commands[0].Words[0] == "copy" && pastedOnly(x, ab, ba) {
			return "a formula copied reads as far from its cell as it did from the one it is of, as the two stand then"
		}
		if strings.Contains(fmt.Sprint(x.Commands[0].Words), "--append") && grownOnly(x, ab, ba) {
			return "a range grows over rows added below it where it is all of the table's column then"
		}
	}
	if fillsIn(a) && fillsIn(b) && sameValues(ab, ba) {
		return "a cell without a number format takes that of the cells above it then, or of those it reads"
	}
	for _, x := range [][2]*Change{{a, b}, {b, a}} {
		words, other := x[0].Commands[0].Words, x[1]
		switch {
		case words[0] == "sheet" && words[1] == "copy":
			// All but the copies have to be the same.
			but := []string{words[3]}
			if y := other.Commands[0].Words; y[0] == "sheet" && y[1] == "copy" {
				but = append(but, y[3])
			}
			if sameCells(ab, ba, but...) == nil {
				return "a copy of a sheet is of the sheet as it stands then"
			}
		case words[0] == "sort":
			if touches(other, x[0].Before, words[1], other.After.Used(areaIn(x[0].Before, words[1]).Sheet).Col2) { // what is written beside its rows goes with them
				return "a sort orders what stands there then"
			}
		case words[0] == "write" && len(words) > 2 && words[2] == "--append" && bare(x[0].Before, words[1]):
			return "the first rows of an empty sheet go to its top"
		case words[0] == "copy":
			if touches(other, x[0].Before, words[1], 0) {
				return "a copy is of what stands there then"
			}
		}
	}
	for _, x := range [][2]*Change{{a, b}, {b, a}} {
		words, other := x[0].Commands[0].Words, x[1].Commands[0].Words
		if words[1] == "delete" && other[1] == "insert" && words[0] == other[0] {
			return "lines put in right beside others taken out are in a range that ended there, or not"
		}
		if words[1] == "delete" && other[0] == "set" && strings.HasPrefix(other[2], "=") {
			return "a formula that is there loses the line it reads; one filled after reads the next that is left"
		}
		if words[0] == "cols" && words[1] == "insert" {
			numbered := regexp.MustCompile(`Column\d+  and Column\d+ $`)
			if err := sameCells(ab, ba); numbered.MatchString(err.Error()) {
				return "a new column of a table is called by the next number that is free"
			}
		}
	}
	return ""
}

// touches tells whether a change is about cells of a block, or moves some of
// them and not others; the block, and so many columns beside it.
func touches(c *Change, w *Workbook, ref string, beside int) bool {
	if !strings.Contains(ref, "!") {
		return true
	}
	area := areaIn(w, ref)
	area.Col1, area.Col2 = max(1, area.Col1-beside), area.Col2+beside
	for _, x := range c.Cells() {
		if area.Has(x.Was) || area.Has(x.Place) {
			return true
		}
	}
	first, ok := c.Way.To(Place{area.Sheet, area.Row1, area.Col1})
	for row := area.Row1; row <= area.Row2; row++ {
		for col := area.Col1; col <= area.Col2; col++ {
			p, in := c.Way.To(Place{area.Sheet, row, col})
			if !ok || !in || p != (Place{first.Sheet, first.Row + row - area.Row1, first.Col + col - area.Col1}) {
				return true
			}
		}
	}
	return false
}

func areaIn(w *Workbook, ref string) Area {
	wb, _ := w.grid()
	sheet, r, err := analyze.Resolve(wb, ref)
	if err != nil || r == nil {
		return Area{}
	}
	return areaOf(sheet, *r)
}

// meet tells whether two changes are about the same cells, where the order
// matters.
func meet(a, b *Change) bool {
	wrote := map[Place]bool{}
	for _, c := range a.Cells() {
		wrote[c.Was] = true
	}
	for _, c := range b.Cells() {
		if c.Written && c.Was != (Place{}) && wrote[c.Was] {
			return true
		}
	}
	return false
}

func TestAgain(t *testing.T) {
	base := costs(t)
	at := func(w *Workbook, ref string) string {
		p, _ := At(ref)
		c := w.Cell(p)
		if c.Formula != "" {
			return c.Formula
		}
		return c.String()
	}
	for _, x := range []struct {
		name    string
		between []Command
		change  []Command
		want    map[string]string
		as      []string // the commands it became
		refused string
	}{
		{
			name:    "a column filled, after a sort",
			between: []Command{Cmd("sort", "Costs", "Price")},
			change:  []Command{Cmd("set", "Costs!E1", "Net", "Costs!E2:E4", "=D2*0.5")},
			want:    map[string]string{"Costs!A2": "Mug", "Costs!E1": "Net", "Costs!E2": "=D2*0.5", "Costs!E4": "=D4*0.5"},
		},
		{
			name:    "a column's look, after a sort",
			between: []Command{Cmd("sort", "Costs", "Price")},
			change:  []Command{Cmd("style", "Costs!A2:A4", "bold"), Cmd("cond", "Costs!B2:B4", "=C2>5", "fill=red"), Cmd("clear", "Costs!A2:A4")},
			want:    map[string]string{"Costs!A2": "", "Costs!A4": "", "Costs!B2": "2"},
			as:      []string{"style Costs!A2:A4 bold", "cond Costs!B2:B4 =C2>5 fill=red", "clear Costs!A2:A4"},
		},
		{
			name:    "one cell, after a sort",
			between: []Command{Cmd("sort", "Costs", "Price")},
			change:  []Command{Cmd("set", "Costs!B2", "7", "Costs!E4", "=B{r}*Sum!$A$1")},
			want:    map[string]string{"Costs!B3": "7", "Costs!E2": "=B2*Sum!$A$1"},
		},
		{
			name:    "rows put in and filled, after rows put in above and a sheet renamed",
			between: []Command{Cmd("rows", "insert", "Costs!1", "-n", "2"), Cmd("sheet", "rename", "Costs", "All costs")},
			change:  []Command{Cmd("rows", "insert", "Costs!3"), Cmd("set", "Costs!A3", "Pen", "Costs!B3", "1", "Costs!C3", "2", "Costs!D3", "=B3*C3"), Cmd("style", "Costs!A3:D3", "bold")},
			want:    map[string]string{"All costs!A5": "Pen", "All costs!D5": "=B5*C5", "All costs!A6": "Bag", "Sum!A1": "=SUM('All costs'!D4:D7)"},
		},
		{
			name:    "a column put in and filled, after a sort and a column before it",
			between: []Command{Cmd("sort", "Costs", "Price"), Cmd("cols", "insert", "Costs!A")},
			change:  []Command{Cmd("cols", "insert", "Costs!C"), Cmd("set", "Costs!C1", "Tax", "Costs!C2:C4", "=B2*0.25")},
			want:    map[string]string{"Costs!D1": "Tax", "Costs!D2": "=C2*0.25", "Costs!D4": "=C4*0.25", "Costs!B2": "Mug"},
		},
		{
			name:    "rows written with formulas, after a row put in",
			between: []Command{Cmd("rows", "insert", "Costs!2")},
			change:  []Command{{Words: []string{"write", "Costs!F1"}, Input: "Half\n=D{r}/2\n=D3/2\n"}},
			want:    map[string]string{"Costs!F1": "Half"},
		},
		{
			name:    "rows written, after a sort and a row put in among them",
			between: []Command{Cmd("sort", "Costs", "Price"), Cmd("rows", "insert", "Costs!3")},
			change:  []Command{{Words: []string{"write", "Costs!E1"}, Input: "Half\n=D{r}/2\n=D3/2\nmug's\n"}},
			want:    map[string]string{"Costs!E1": "Half", "Costs!E2": "mug's", "Costs!E3": "", "Costs!E4": "=D4/2", "Costs!E5": "=D5/2"},
		},
		{
			name:    "a sort by a letter, after a column put in",
			between: []Command{Cmd("cols", "insert", "Costs!B")},
			change:  []Command{Cmd("sort", "Costs!A1:D4", "C:desc")},
			want:    map[string]string{"Costs!A2": "Mug", "Costs!E2": "=C2*D2"},
		},
		{
			name:    "what it is about is gone",
			between: []Command{Cmd("rows", "delete", "Costs!3")},
			change:  []Command{Cmd("set", "Costs!B3", "7")},
			refused: "Costs!B3 is not there any more",
		},
		{
			name:    "what it reads is gone",
			between: []Command{Cmd("cols", "delete", "Costs!B")},
			change:  []Command{Cmd("set", "Costs!E2", "=B2*2")},
			refused: "reads what is not there any more",
		},
		{
			name:    "a script, and rows moved",
			between: []Command{Cmd("rows", "delete", "Costs!3")},
			change:  []Command{{Words: []string{"script"}, Input: "workbook.getActiveWorksheet().getRange('A9').setValue(1)"}},
			refused: "cannot be told",
		},
	} {
		t.Run(x.name, func(t *testing.T) {
			between, err := base.Run(x.between...)
			if err != nil {
				t.Fatal(err)
			}
			change, err := base.Run(x.change...)
			if err != nil {
				t.Fatal(err)
			}
			again, err := change.Again(between.After, between.Way)
			if x.refused != "" {
				if err == nil || !strings.Contains(err.Error(), x.refused) {
					t.Fatalf("it says %v", err)
				}
				return
			}
			if err != nil {
				t.Fatal(err)
			}
			if got := strings.ReplaceAll(strings.Join(commands([]*Change{again}), "\n"), "'", ""); x.as != nil && got != strings.Join(x.as, "\n") {
				t.Errorf("it became\n%s", got)
			}
			for ref, want := range x.want {
				if got := at(again.After, ref); got != want {
					t.Errorf("%s holds %s, not %s", ref, got, want)
				}
			}
			if t.Failed() {
				for p, c := range again.After.Cells(again.After.Used(again.After.Sheets()[0])) {
					fmt.Println(p, c.Formula, c)
				}
			}
		})
	}
}

func commands(cs []*Change) (out []string) {
	for _, c := range cs {
		for _, x := range c.Commands {
			out = append(out, x.String())
		}
	}
	return out
}

// elsewhere tells whether a change that adds rows to a table found another place
// for them when it was made again, or made room for them otherwise: other is what
// went before it then.
func elsewhere(alone, again, other *Change) bool {
	var puts [2]Area
	var room [2]string
	for i, c := range []*Change{alone, again} {
		for _, s := range c.Way.steps {
			switch {
			case s.Put != nil:
				puts[i] = s.Put.Of
			case s.Lines != nil:
				room[i] += fmt.Sprint(s.Lines.Cols, s.Lines.N, s.Lines.To > 0, " ")
			}
		}
	}
	if puts[0].Row1 == 0 || !strings.Contains(fmt.Sprint(alone.Commands[0].Words), "--append") {
		return false
	}
	to, ok := other.Way.To(Place{Sheet: puts[0].Sheet, Row: puts[0].Row1})
	return !ok || to.Row != puts[1].Row1 || room[0] != room[1]
}

// grownOnly tells whether two workbooks differ only in ranges that took in the rows
// a change added, or did not, and what comes of those.
func grownOnly(c *Change, a, b *Workbook) bool {
	given := map[Place]bool{}
	for _, x := range c.Cells() {
		given[x.Place] = x.Written && x.After.Formula == ""
	}
	for _, sheet := range a.Sheets() {
		if a.Used(sheet) != b.Used(sheet) {
			return false
		}
		for p, x := range a.Cells(a.Used(sheet)) {
			y := b.Cell(p)
			if x != y && (given[p] || overAdded(c, p.Sheet, x.Formula) != overAdded(c, p.Sheet, y.Formula)) {
				return false
			}
		}
	}
	return true
}

// pastedOnly tells whether two workbooks differ only in the formulas a copy
// pasted, and what comes of them.
func pastedOnly(c *Change, a, b *Workbook) bool {
	pasted := map[Place]bool{}
	for _, x := range c.Cells() {
		pasted[x.Place] = x.Written && x.After.Formula != ""
	}
	for _, sheet := range a.Sheets() {
		if a.Used(sheet) != b.Used(sheet) {
			return false
		}
		for p, x := range a.Cells(a.Used(sheet)) {
			if y := b.Cell(p); x != y && (x.Formula == "" || y.Formula == "" || x.Formula != y.Formula && !pasted[p]) {
				return false
			}
		}
	}
	return true
}

// knownOnly tells whether two workbooks differ only in results that one of them
// cannot tell.
func knownOnly(a, b *Workbook) bool {
	for _, sheet := range a.Sheets() {
		for p, x := range a.Cells(a.Used(sheet)) {
			if y := b.Cell(p); x != y && (x.Formula != y.Formula || !x.Unknown && !y.Unknown) {
				return false
			}
		}
	}
	return true
}

// fillsIn tells whether a change writes cells, or moves them only: neither gives
// a look by its own words.
func fillsIn(c *Change) bool {
	return slices.Contains([]string{"set", "write", "copy", "rows", "cols", "move", "sort", "clear"}, c.Commands[0].Words[0])
}

// sameValues tells whether two workbooks hold the same, but for number formats.
func sameValues(a, b *Workbook) bool {
	for _, sheet := range a.Sheets() {
		if a.Used(sheet) != b.Used(sheet) {
			return false
		}
		for p, c := range a.Cells(a.Used(sheet)) {
			d := b.Cell(p)
			c.Format, d.Format, c.format, d.format = "", "", grid.Format{}, grid.Format{}
			if c != d {
				return false
			}
		}
	}
	return true
}

// sortedRows is how many rows a change sorted.
func sortedRows(c *Change) (n int) {
	for _, s := range c.Way.steps {
		if s.Sorted != nil {
			n += s.Sorted.Area.Row2 - s.Sorted.Area.Row1 + 1
		}
	}
	return n
}

func bare(w *Workbook, ref string) bool {
	a, ok := Over(ref)
	return ok && w.Used(a.Sheet).Row2 == 0
}
