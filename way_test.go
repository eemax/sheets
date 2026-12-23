package sheets

import (
	"encoding/json"
	"math/rand"
	"reflect"
	"testing"
)

// randomWay makes a way of steps on small sheets, whose edges are near.
func randomWay(r *rand.Rand, n int) Way {
	var w Way
	names := []string{"A", "B"}
	for range n {
		sheet := names[r.Intn(len(names))]
		switch r.Intn(7) {
		case 0, 1, 2:
			l := &lineStep{Sheet: sheet, Cols: r.Intn(2) == 0, At: 1 + r.Intn(8), N: 1 + r.Intn(3)}
			if r.Intn(2) == 0 {
				l.N = -l.N
			}
			if r.Intn(3) == 0 {
				l.From = 1 + r.Intn(4)
				l.To = l.From + r.Intn(4)
			}
			w.steps = append(w.steps, step{Lines: l})
		case 3:
			a := Area{Sheet: sheet, Row1: 1 + r.Intn(6), Col1: 1 + r.Intn(6)}
			a.Row2, a.Col2 = a.Row1+r.Intn(3), a.Col1+r.Intn(3)
			w.steps = append(w.steps, step{Moved: &moveStep{a, names[r.Intn(len(names))], r.Intn(5), r.Intn(5)}})
		case 4:
			a := Area{sheet, 2, 2, 7, 5}
			w.steps = append(w.steps, step{Sorted: &sortStep{Area: a, To: r.Perm(6)}})
		case 5:
			w.steps = append(w.steps, step{Sheet: &sheetStep{Now: "New"}})
		case 6:
			w.steps = append(w.steps, step{Sheet: &sheetStep{Was: names[0], Now: "C"}})
			names = []string{"C", "B"}
		}
	}
	return w
}

// A way leads each cell to one place, back to where it was, and an area to
// where its cells go, however many steps.
func TestWay(t *testing.T) {
	for seed := range int64(600) {
		r := rand.New(rand.NewSource(seed))
		w := randomWay(r, 1+r.Intn(5))
		back := w.Back()
		seen := map[Place]Place{}
		for _, sheet := range []string{"A", "B"} {
			for row := 1; row <= 14; row++ {
				for col := 1; col <= 14; col++ {
					p := Place{sheet, row, col}
					q, ok := w.To(p)
					if !ok {
						continue
					}
					if other, twice := seen[q]; twice {
						t.Fatalf("seed %d: %v and %v both go to %v: %v", seed, p, other, q, w.Steps())
					}
					seen[q] = p
					if b, ok := back.To(q); !ok || b != p {
						t.Fatalf("seed %d: %v goes to %v, and back to %v %v: %v", seed, p, q, b, ok, w.Steps())
					}
					if b, ok := w.From(q); !ok || b != p {
						t.Fatalf("seed %d: From(%v) is %v %v, not %v: %v", seed, q, b, ok, p, w.Steps())
					}
				}
			}
		}
		// A cell no other went to was not there.
		for _, sheet := range []string{"A", "B", "C", "New"} {
			for row := 1; row <= 6; row++ {
				for col := 1; col <= 6; col++ {
					q := Place{sheet, row, col}
					p, ok := w.From(q)
					if fw, there := w.To(p); ok && (!there || fw != q) {
						t.Fatalf("seed %d: %v came from %v, which goes to %v %v: %v", seed, q, p, fw, there, w.Steps())
					}
				}
			}
		}
		a := Area{"A", 1 + r.Intn(6), 1 + r.Intn(6), 0, 0}
		a.Row2, a.Col2 = a.Row1+r.Intn(8), a.Col1+r.Intn(8)
		want := map[Place]bool{}
		for row := a.Row1; row <= a.Row2; row++ {
			for col := a.Col1; col <= a.Col2; col++ {
				if q, ok := w.To(Place{"A", row, col}); ok {
					want[q] = true
				}
			}
		}
		got := map[Place]bool{}
		for _, b := range w.Areas(a) {
			for row := b.Row1; row <= b.Row2; row++ {
				for col := b.Col1; col <= b.Col2; col++ {
					q := Place{b.Sheet, row, col}
					if got[q] {
						t.Fatalf("seed %d: %v twice in the areas of %v", seed, q, a)
					}
					got[q] = true
				}
			}
		}
		if !reflect.DeepEqual(want, got) {
			t.Fatalf("seed %d: the cells of %v go to %v, its areas say %v: %v", seed, a, want, got, w.Steps())
		}
		kept, err := json.Marshal(w)
		if err != nil {
			t.Fatal(err)
		}
		var read Way
		if err := json.Unmarshal(kept, &read); err != nil || !reflect.DeepEqual(read, w) {
			t.Fatalf("seed %d: read back as %v (%v), was %v", seed, read.Steps(), err, w.Steps())
		}
	}
}

// Whole lines and sheets go where all of them goes.
func TestWayLines(t *testing.T) {
	w := Way{steps: []step{
		{Lines: &lineStep{Sheet: "Costs", At: 5, N: 2}},
		{Sorted: &sortStep{Area: Area{"Costs", 2, 1, 4, 3}, To: []int{2, 0, 1}}},
		{Lines: &lineStep{Sheet: "Costs", Cols: true, At: 2, N: -1}},
		{Lines: &lineStep{Sheet: "Costs", Cols: true, At: 1, N: 1, From: 1, To: 3}},
		{Sheet: &sheetStep{Was: "Costs", Now: "Net costs"}},
	}}
	for _, c := range []struct {
		p    Place
		want string
	}{
		{Place{"costs", 5, 0}, "'Net costs'!7:7"},
		{Place{"Costs", 2, 0}, "'Net costs'!2:2"},
		{Place{"Costs", 2, 1}, "'Net costs'!A4"},
		{Place{"Costs", 0, 3}, "'Net costs'!B:B"},
		{Place{"Costs", 0, 2}, ""},
		{Place{"Costs", 0, 0}, "Net costs"},
		{Place{"Other", 0, 0}, "Other"},
	} {
		q, ok := w.To(c.p)
		if got := q.String(); ok != (c.want != "") || ok && got != c.want {
			t.Errorf("%v goes to %q %v, want %q", c.p, got, ok, c.want)
		}
	}
	if _, ok := w.From(Place{"Net costs", 6, 0}); ok {
		t.Error("a row put in was there before")
	}
}
