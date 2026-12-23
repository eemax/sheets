package sheets

import (
	"encoding/json"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"sync/atomic"
	"testing"
)

// Two changes made one after the other come to the same whichever is first,
// each led to where the other put things.
func TestAgainEither(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	var same, other, refused atomic.Int64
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
			if err := sameCells(ab.After, ba.After); err != nil {
				other.Add(1)
				// The two editors store the rest of an array's results differently there.
				if name := filepath.Base(file); name != "arrays_openpyxl.xlsx" && (plainly(x) && lines(y) || plainly(y) && lines(x)) {
					t.Errorf("%v and %v: %v", x, y, err)
				}
				if os.Getenv("AGAIN") != "" {
					t.Logf("%v and %v: %v", x, y, err)
				}
				continue
			}
			same.Add(1)
		}
	})
	if raceSlow == 1 && !testing.Short() && (same.Load() < 200 || other.Load()*8 > same.Load() || refused.Load()*8 > same.Load()) {
		t.Errorf("of the pairs %d come to the same, %d do not and %d are refused", same.Load(), other.Load(), refused.Load())
	}
	t.Logf("%d pairs come to the same, %d do not, %d are refused", same.Load(), other.Load(), refused.Load())
}

// plainly tells whether a command is about cells alone, and lines whether it only
// puts lines in or gives a sheet another name: in either order, those have to
// come to the same.
func plainly(c Command) bool {
	return slices.Contains([]string{"set", "write", "clear", "style", "note", "cond"}, c.Words[0])
}

func lines(c Command) bool {
	return c.Words[1] == "insert" || c.Words[1] == "rename"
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

// made makes changes again on w, one after the other, each led from where it
// was: from is the way there from the version the first was made on.
func made(w *Workbook, from Way, changes []*Change) (out []*Change, way Way, err error) {
	for _, c := range changes {
		again, err := c.Again(w, from)
		if err != nil {
			return nil, from, err
		}
		from, w = from.Along(c.Way, again.Way), again.After
		out = append(out, again)
	}
	return out, from, nil
}

// A change taken out of the middle of a history, and put back in it, leaves the
// workbook that was there: but for a few, where what tells two rows apart is lost
// on the way.
func TestAgainMiddle(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	var same, other, refused atomic.Int64
	eachBook(t, func(t *testing.T, i int, file string) {
		first := opened(t, file)
		if first == nil {
			return
		}
		r := rand.New(rand.NewSource(seed*1000 + int64(i)))
		var all []*Change
		w := first
		for range 30 {
			if c, err := w.Run(anEdit(r, w)); err == nil && c.Changed() {
				all, w = append(all, c), c.After
			}
			if len(all) == 6 || testing.Short() && len(all) == 3 {
				break
			}
		}
		for k := range len(all) - 1 {
			without, way, err := made(all[k].Before, all[k].Way.Back(), all[k+1:])
			if err != nil {
				refused.Add(1)
				continue
			}
			// Every cell is led from the one to the other, and back.
			data, err := json.Marshal(way)
			if err != nil {
				t.Fatal(err)
			}
			var read Way
			if err := json.Unmarshal(data, &read); err != nil {
				t.Fatal(err)
			}
			for _, sheet := range w.Sheets() {
				for p := range w.Cells(w.Used(sheet)) {
					q, ok := way.To(p)
					if q2, ok2 := read.To(p); q != q2 || ok != ok2 {
						t.Fatalf("%v goes to %v, and by the way written down to %v", p, q, q2)
					}
					if !ok {
						continue
					}
					if back, ok := way.From(q); !ok || back != p {
						t.Fatalf("without change %d of %v, %v is %v, which was %v (%v)", k, commands(all), p, q, back, ok)
					}
					if as := way.Areas(p.area()); len(as) != 1 || as[0] != q.area() {
						t.Fatalf("without change %d of %v, %v is %v and %v", k, commands(all), p, q, as)
					}
				}
			}
			with, _, err := made(all[k].After, all[k].Way, without)
			if err != nil {
				refused.Add(1)
				continue
			}
			if err := sameCells(w, with[len(with)-1].After); err != nil {
				other.Add(1)
				if os.Getenv("AGAIN") != "" {
					t.Logf("change %d out of %v and back in: %v\n%v\n%v", k, commands(all), err, commands(without), commands(with))
				}
				continue
			}
			same.Add(1)
		}
	})
	if raceSlow == 1 && !testing.Short() && (same.Load() < 250 || other.Load()*40 > same.Load() || refused.Load()*5 > same.Load()) {
		t.Errorf("%d histories are as they were, %d are not and %d are refused", same.Load(), other.Load(), refused.Load())
	}
	t.Logf("%d histories are as they were, %d are not, %d are refused", same.Load(), other.Load(), refused.Load())
}

func commands(cs []*Change) (out []string) {
	for _, c := range cs {
		for _, x := range c.Commands {
			out = append(out, x.String())
		}
	}
	return out
}
