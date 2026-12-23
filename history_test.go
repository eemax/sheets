package sheets

import (
	"encoding/json"
	"errors"
	"math/rand"
	"os"
	"reflect"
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
	eachBook(t, func(t *testing.T, i int, file string) {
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
