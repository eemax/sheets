package sheets

import (
	"encoding/json"
	"errors"
	"math/rand"
	"os"
	"reflect"
	"regexp"
	"strconv"
	"strings"
	"sync/atomic"
	"testing"
)

// A history with some of its changes in comes to the same whatever was taken out
// and put back on the way there, and after it was written down and read. The way
// from one to another leads every cell there, and back.
func TestHistories(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	var turned, stood, read atomic.Int64
	bookCases(t, true, func(t *testing.T, i int, file string) {
		first := opened(t, file)
		if first == nil {
			return
		}
		r := rand.New(rand.NewSource(seed*1000 + int64(i)))
		h := NewHistory(first)
		size := 7
		if testing.Short() {
			size = 4
		}
		for try := 0; try < 40 && len(h.Changes()) < size; try++ {
			c, err := h.Now().Run(anEdit(r, h.Now()))
			if err != nil || !c.Changed() {
				continue
			}
			if h, err = h.Then(c); err != nil {
				t.Fatal(err)
			}
			if r.Intn(3) == 0 { // some are made while another is out
				if out, err := h.Without(r.Intn(len(h.Changes()))); err == nil {
					h = out
				}
			}
		}
		same := func(what string, a, b *History) {
			t.Helper()
			if err := sameCells(a.Now(), b.Now()); err != nil {
				t.Errorf("%s: %v\n%v\n%v", what, err, steps(a), steps(b))
			}
		}
		n := len(h.Changes())
		for range 2 * n {
			i, j := r.Intn(n), r.Intn(n)
			a, errA := h.Without(i)
			if errA != nil {
				var at *Stands
				if !errors.As(errA, &at) || at.Change <= i && h.Changes()[at.Change] == nil {
					t.Fatalf("without %d: %v", i, errA)
				}
				stood.Add(1)
				continue
			}
			turned.Add(1)
			if h.Changes()[i] != nil {
				back, err := a.With(i)
				if err != nil {
					t.Fatalf("change %d is out, and does not go in: %v\n%v", i, err, steps(h))
				}
				same("out and in again", h, back)
			}
			both, err := h.Without(i, j)
			two, err2 := a.Without(j)
			if (err == nil) != (err2 == nil) {
				t.Fatalf("without %d and %d: %v, and one by one: %v", i, j, err, err2)
			}
			if err == nil {
				same("one by one, and both", both, two)
			}
			way := h.WayTo(a)
			for _, sheet := range h.Now().Sheets() {
				for p := range h.Now().Cells(h.Now().Used(sheet)) {
					q, ok := way.To(p)
					if !ok {
						continue
					}
					if back, ok := way.From(q); !ok || back != p {
						t.Fatalf("without %d of %v, %v is %v, which was %v (%v)", i, steps(h), p, q, back, ok)
					}
				}
			}
		}
		data, err := json.Marshal(h)
		if err != nil {
			t.Fatal(err)
		}
		again, err := OpenHistory(opened(t, file), data)
		if err != nil {
			if strings.Contains(strings.Join(steps(h), "\n"), "RAND") {
				return
			}
			t.Fatalf("%v\n%v", err, steps(h))
		}
		read.Add(1)
		same("read again", h, again)
		if !reflect.DeepEqual(steps(h), steps(again)) {
			t.Errorf("read again, its steps are %v, not %v", steps(again), steps(h))
		}
	})
	t.Logf("%d changes taken out, %d stood; %d histories read again", turned.Load(), stood.Load(), read.Load())
	if raceSlow == 1 && !testing.Short() && (turned.Load() < 800 || read.Load() < 60) {
		t.Error("too few to tell")
	}
}

func steps(h *History) (out []string) {
	for _, c := range h.Changes() {
		if c == nil {
			out = append(out, "-")
			continue
		}
		for _, x := range c.Commands {
			out = append(out, x.String())
		}
	}
	return out
}

func TestHistory(t *testing.T) {
	h := NewHistory(costs(t))
	do := func(words ...string) {
		t.Helper()
		c, err := h.Now().Run(Cmd(words...))
		if err != nil {
			t.Fatal(err)
		}
		if h, err = h.Then(c); err != nil {
			t.Fatal(err)
		}
	}
	at := func(h *History, ref string) string {
		p, _ := At(ref)
		return h.Now().Cell(p).String()
	}
	do("set", "Costs!B4", "20") // the mug, last of three, is the dearest now
	do("sort", "Costs", "Price")
	do("set", "Costs!C4", "1") // the mug's pieces
	out, err := h.Without(0)
	if err != nil {
		t.Fatal(err)
	}
	// Without its price the mug is first of the sorted; its pieces are still its own.
	if got := at(out, "Costs!A2") + " " + at(out, "Costs!C2") + ", " + at(out, "Costs!A4") + " " + at(out, "Costs!C4"); got != "Mug 1, Bag 3" {
		t.Errorf("without the price: %s", got)
	}
	do("rows", "insert", "Costs!2")
	do("set", "Costs!A2", "Pen")
	_, err = h.Without(3)
	var stands *Stands
	if !errors.As(err, &stands) || stands.Change != 4 || !strings.Contains(err.Error(), "Costs!A2 is not there any more") {
		t.Errorf("without the row the pen is in: %v", err)
	}
	if out, err = h.Without(3, 4); err != nil || at(out, "Costs!A2") != "Cap" {
		t.Errorf("without both: %v", err)
	}
	if _, err := h.Then(h.Changes()[0]); err == nil {
		t.Error("a change made elsewhere goes in")
	}
	data, _ := json.Marshal(h)
	if _, err := OpenHistory(h.Now(), data); err == nil || !strings.Contains(err.Error(), "another workbook") {
		t.Errorf("on another workbook: %v", err)
	}
}

// All that stands on a change is named in one answer, with the reason for each, and
// what is left without them is there already.
func TestStands(t *testing.T) {
	h := NewHistory(costs(t))
	for _, line := range []string{
		"rows insert Costs!2", "set Costs!A2 Pen Costs!B2 3 Costs!C2 4", "set Costs!D1 Paid", "style Costs!A2 bold",
		"note Costs!A2 new", "set Costs!D3 yes", "set Sum!C1 =Costs!B2",
	} {
		h = then(t, h, line)
	}
	_, err := h.Without(0)
	var on *Stands
	if !errors.As(err, &on) {
		t.Fatal(err)
	}
	var all []int
	for _, s := range on.All {
		if all = append(all, s.Change); s.Err == nil {
			t.Errorf("change %d stands on it for no reason", s.Change)
		}
	}
	if !reflect.DeepEqual(all, []int{1, 3, 4, 6}) || on.Change != 1 || on.Err != on.All[0].Err {
		t.Fatalf("what stands on it: %v", all)
	}
	out, err := h.Without(append(all, 0)...)
	if err != nil {
		t.Fatal(err)
	}
	if err := sameCells(out.Now(), on.Rest.Now()); err != nil || !reflect.DeepEqual(steps(out), steps(on.Rest)) {
		t.Errorf("without them %v, and Rest is %v: %v", steps(out), steps(on.Rest), err)
	}
	if back, err := on.Rest.With(0, 1, 3, 4, 6); err != nil || sameCells(back.Now(), h.Now()) != nil {
		t.Errorf("put back, it is another: %v", err)
	}
}

func then(t *testing.T, h *History, line string) *History {
	t.Helper()
	cmds, err := Parse(line)
	if err != nil {
		t.Fatal(err)
	}
	c, err := h.Now().Run(cmds...)
	if err != nil {
		t.Fatal(err)
	}
	if h, err = h.Then(c); err != nil {
		t.Fatal(err)
	}
	return h
}

// A stored history of which a change comes to something else than it did keeps those
// before it, and says which one it is.
func TestHistoryStops(t *testing.T) {
	h := NewHistory(costs(t))
	for _, line := range []string{"set Costs!B4 20", "sort Costs Price", "set Costs!C4 1", "set Costs!D1 Paid", "set Costs!D4 yes"} {
		h = then(t, h, line)
	}
	whole := h
	h, err := h.Without(0)
	if err != nil {
		t.Fatal(err)
	}
	data, err := json.Marshal(h)
	if err != nil {
		t.Fatal(err)
	}
	for _, c := range []struct {
		name   string
		was    string // of what was written down
		now    string
		change int // the first that is not back; 9: all are
		in     string
		says   string
	}{
		{"as it was", "", "", 9, "01111", ""},
		{"one comes to something else", `["set","Costs!D1","Paid"]`, `["set","Costs!D1","Payed"]`, 3, "011", "something else"},
		{"one is refused", `["set","Costs!C4","1"]`, `["sett","Costs!C4","1"]`, 2, "01", "not made any more"},
		{"the first one is", `["set","Costs!B4","20"]`, `["set","Costs!B4","21"]`, 0, "", "something else"},
		{"one comes to something else only where it is made again", `"here":"`, `"here":"0`, 1, "0", "something else"},
	} {
		text := strings.Replace(string(data), c.was, c.now, 1)
		if c.was != "" && text == string(data) {
			t.Fatalf("%s: nothing to change in %s", c.name, data)
		}
		got, err := OpenHistory(costs(t), []byte(text))
		var at *Stopped
		switch {
		case c.change == 9:
			if err != nil {
				t.Errorf("%s: %v", c.name, err)
			}
		case !errors.As(err, &at) || at.Change != c.change || !strings.Contains(err.Error(), c.says):
			t.Errorf("%s: %v", c.name, err)
		}
		if got == nil {
			t.Errorf("%s: no history", c.name)
			continue
		}
		if in := bits(got.Changes()); in != c.in {
			t.Errorf("%s: it has %s, should have %s", c.name, in, c.in)
		}
		if n := len(got.Changes()); n > 1 { // and it goes on as any
			if _, err := got.With(0); err != nil {
				t.Errorf("%s: %v", c.name, err)
			}
			then(t, got, "set Costs!A9 more")
		}
	}

	// One written down before each change had its mark.
	old := regexp.MustCompile(`,"(first|here)":"[^"]+"`).ReplaceAllString(string(data), "")
	if strings.Contains(old, "here") || old == string(data) {
		t.Fatal(old)
	}
	if got, err := OpenHistory(costs(t), []byte(old)); err != nil || sameCells(got.Now(), h.Now()) != nil {
		t.Errorf("without marks: %v", err)
	}
	if _, err := whole.Without(1); err != nil {
		t.Error(err)
	}
}

// A row that comes back stays empty in a column filled when it was not there: the
// change says so, and gives the command that fills it, which works.
func TestLeftEmpty(t *testing.T) {
	const book = "write S!A1 <<END\nname\tprice\nd\t4\na\t1\nc\t3\ne\t5\nb\t2\nEND\n"
	for _, c := range []struct{ name, first, last, wants string }{
		{"one between", "rows delete S!4", "set S!C2:C5 =B2*2", "set 'S!C4' '=B4*2'"},
		{"two between", "rows delete S!3:4", "set S!C2:C4 =B2*2", "set 'S!C3:C4' '=B3*2'"},
		{"a word", "rows delete S!4", "set S!C2:C5 yes", "set 'S!C4' yes"},
		{"a number below nothing", "rows delete S!4", "set S!C2:C5 -5", "set -- 'S!C4' -5"},
		{"the last", "rows delete S!6", "set S!C2:C5 =B2*2", "set 'S!C6' '=B6*2'"},
		{"the first", "rows delete S!2", "set S!C2:C5 =B2*2", "set 'S!C2' '=B2*2'"},
		{"written as a block", "rows delete S!4", "write S!C1 <<END\ntwice\n=B{r}*2\n=B{r}*2\n=B{r}*2\n=B{r}*2\nEND", "set 'S!C4' '=B4*2'"},
		{"each its own", "rows delete S!4", "write S!C1 <<END\nw\nx\ny\nz\nu\nEND", ""},
		{"an empty row", "rows insert S!4\nrows delete S!4", "set S!C2:C6 =B2*2", ""},
		{"a row that goes", "rows insert S!4", "set S!C2:C7 =B2*2", ""},
		{"a look", "rows delete S!4", "style S!A2:B5 bold", ""},
		{"one cell", "rows delete S!4", "set S!C4 9", ""},
	} {
		w, err := New("S.xlsx")
		if err != nil {
			t.Fatal(err)
		}
		h := then(t, NewHistory(w), book)
		h = then(t, then(t, NewHistory(h.Now()), c.first), c.last)
		out, err := h.Without(0)
		if err != nil {
			t.Errorf("%s: %v", c.name, err)
			continue
		}
		again := out.Changes()[1]
		var got []string
		for _, f := range again.leftEmpty() {
			got = append(got, f.Commands[0].String())
		}
		if strings.Join(got, "; ") != c.wants {
			t.Errorf("%s: it gives %q, should give %q\n%v", c.name, got, c.wants, steps(out))
			continue
		}
		if c.wants == "" {
			continue
		}
		if r := again.Report(); !strings.Contains(r, "to finish: S!C") || !strings.Contains(r, c.wants) {
			t.Errorf("%s: it does not say so: %s", c.name, r)
		}
		done := then(t, out, c.wants)
		if left := done.Changes()[2].leftEmpty(); left != nil {
			t.Errorf("%s: after it, %v", c.name, left)
		}
		for r := 2; r <= 6; r++ {
			if done.Now().Cell(Place{"S", r, 3}).String() == "" {
				t.Errorf("%s: row %d is empty still", c.name, r)
			}
		}
	}
}
