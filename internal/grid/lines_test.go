package grid

import (
	"math/rand"
	"slices"
	"testing"
)

// TestLines holds what moves lines to the plain way, a line at a time.
func TestLines(t *testing.T) {
	r := rand.New(rand.NewSource(1))
	for range 3000 {
		on, level := make([]bool, 41), make([]int, 41)
		for i := 1; i <= 30; i++ {
			on[i], level[i] = r.Intn(3) > 0, max(0, r.Intn(5)-2)
		}
		runs := func(on []bool) (out []Run) {
			for i, x := range on {
				if x {
					out = AddRun(out, i, i)
				}
			}
			return out
		}
		levels := func(ls []int) (out []Level) {
			for i, l := range ls {
				out = AddLevel(out, i, i, l)
			}
			return out
		}
		at, n := 1+r.Intn(32), 1+r.Intn(5)
		a, l := runs(on), levels(level)
		in, lin := slices.Insert(slices.Clone(on), at, make([]bool, n)...), slices.Insert(slices.Clone(level), at, make([]int, n)...)
		if got := MoveLines(a, at, n); !slices.Equal(got, runs(in)) {
			t.Fatalf("%v with %d put in before %d: %v, want %v", a, n, at, got, runs(in))
		}
		if got := MoveLevels(l, at, n); !slices.Equal(got, levels(lin)) {
			t.Fatalf("%v with %d put in before %d: %v, want %v", l, n, at, got, levels(lin))
		}
		out, lout := slices.Delete(slices.Clone(on), at, at+n), slices.Delete(slices.Clone(level), at, at+n)
		if got := MoveLines(a, at, -n); !slices.Equal(got, runs(out)) {
			t.Fatalf("%v with %d taken out from %d: %v, want %v", a, n, at, got, runs(out))
		}
		if got := MoveLevels(l, at, -n); !slices.Equal(got, levels(lout)) {
			t.Fatalf("%v with %d taken out from %d: %v, want %v", l, n, at, got, levels(lout))
		}
		k, lv := 1+r.Intn(35), r.Intn(4)
		was, now := on[k], !on[k]
		on[k], level[k] = now, lv
		if got := PutRun(slices.Clone(a), k, now); !slices.Equal(got, runs(on)) {
			t.Fatalf("%v with %d %v, was %v: %v, want %v", a, k, now, was, got, runs(on))
		}
		if got := PutLevel(l, k, lv); !slices.Equal(got, levels(level)) {
			t.Fatalf("%v with %d at %d: %v, want %v", l, k, lv, got, levels(level))
		}
	}
}

// TestShare moves rows and columns of a sheet that shares its rows, and looks after the other.
func TestShare(t *testing.T) {
	r := rand.New(rand.NewSource(2))
	for range 400 {
		a := NewSheet("A")
		for row := 1; row <= 20; row++ {
			for col := 1; col <= r.Intn(9); col++ {
				a.Set(row, col, Cell{Kind: Number, Num: float64(row*100 + col)})
			}
		}
		was, b := a.Clone(), a.Share()
		at, n := 1+r.Intn(10), 1+r.Intn(3)
		kind := r.Intn(4)
		b.OwnRow(2)
		b.Set(2, 3, Cell{Kind: Text, Text: "x"})
		mid := b.Clone()
		switch kind {
		case 0:
			b.PutRows(at, n)
		case 1:
			b.TakeRows(at, at+n-1)
		case 2:
			b.PutCols(at, n, 1, 9)
			b.PutCols(at, n, 10, MaxRows)
		case 3:
			b.TakeCols(at, at+n-1, 1, MaxRows)
		}
		for row := 1; row <= 26; row++ {
			for col := 1; col <= 14; col++ {
				if a.Get(row, col) != was.Get(row, col) {
					t.Fatalf("the other sheet changed at %s", CellName(row, col))
				}
				r0, c0, in := row, col, true
				switch {
				case kind == 0 && row >= at:
					r0, in = row-n, row >= at+n
				case kind == 1 && row >= at:
					r0 = row + n
				case kind == 2 && col >= at:
					c0, in = col-n, col >= at+n
				case kind == 3 && col >= at:
					c0 = col + n
				}
				want := Cell{}
				if in {
					want = mid.Get(r0, c0)
				}
				if got := b.Get(row, col); got != want {
					t.Fatalf("kind %d at %d, %d lines: %s holds %v, want %v", kind, at, n, CellName(row, col), got, want)
				}
			}
		}
	}
}
