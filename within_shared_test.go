package sheets

import (
	"context"
	"errors"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
)

func unknownIn(w *Workbook, row1, row2 int) (n int) {
	for _, c := range w.Cells(Area{"S", row1, 5, row2, 5}) {
		if c.Unknown {
			n++
		}
	}
	return n
}

// The time a program gives one question is that question's own: what was asked before does
// not count, and what it had no time for is not left out for anybody else.
func TestTimeIsOfWhoAsks(t *testing.T) {
	const rows = 4000
	w := slowBook(t, rows, true)
	start := time.Now()
	if n := unknownIn(w, 1, 1500); n > 0 {
		t.Fatalf("%d of the first rows are unknown", n)
	}
	before := time.Since(start)
	// Less than what was asked before took, and more than enough for one cell.
	given := WithTime(context.Background(), before*9/10)
	c, err := Within(given, func() (Cell, error) { return w.Cell(Place{"S", 3500, 5}), nil })
	if err != nil || c.Unknown {
		t.Errorf("given %v after %v were spent: %v, %v", before*9/10, before, c, err)
	}

	w = slowBook(t, rows, true)
	short := WithTime(context.Background(), before/20)
	peek := func() int {
		n, err := Within(short, func() (int, error) { return unknownIn(w, 1, 1500), nil })
		if err != nil {
			t.Fatal(err)
		}
		return n
	}
	first := peek()
	if first == 0 {
		t.Fatal("there was time for all: the test needs some left out")
	}
	if says, _ := w.Why(Place{"S", 3000, 5}); says != "" {
		t.Errorf("after a peek at others, a cell is unknown: %s", says)
	}
	if n := unknownIn(w, 3000, 3099); n > 0 {
		t.Errorf("after a peek at others, %d of 100 cells never asked are unknown", n)
	}
	// One peek after the other comes further, and with the usual time all are there.
	if n := peek(); n >= first {
		t.Errorf("a second peek leaves out %d, the first %d", n, first)
	}
	if n := unknownIn(w, 1, 1500); n > 0 {
		t.Errorf("%d are unknown for who has time", n)
	}
	if want, got := slowBook(t, rows, true), w; true {
		for _, row := range []int{1, 700, 1500, 3050} {
			if a, b := want.Cell(Place{"S", row, 5}), got.Cell(Place{"S", row, 5}); a != b {
				t.Errorf("row %d: %v, and %v in a workbook asked once", row, b, a)
			}
		}
	}
}

// A question that is ended costs no other its results, and what it had come to stays: a
// program that ends one at every scroll gets there.
func TestEndedKeepsResults(t *testing.T) {
	const rows = 4000
	w := slowBook(t, rows, true)
	start, cpu := time.Now(), testwork.CPU()
	unknownIn(w, 1, 1500)
	first, work := time.Since(start), testwork.CPU()-cpu
	ended := func(row1, row2 int) bool {
		ctx, cancel := context.WithTimeout(context.Background(), first/10)
		defer cancel()
		_, err := Within(ctx, func() (int, error) { return unknownIn(w, row1, row2), nil })
		if err != nil && !errors.Is(err, ErrEnded) {
			t.Fatal(err)
		}
		return err != nil
	}
	if !ended(1501, rows) {
		t.Fatal("it was not ended")
	}
	cpu = testwork.CPU()
	if n := unknownIn(w, 1, 1500); n > 0 {
		t.Errorf("%d are unknown", n)
	}
	if again := testwork.CPU() - cpu; again > work/3 {
		t.Errorf("the first rows took %v, and %v once another question was ended (CPU)", work, again)
	}
	times := 1
	for ; ended(1501, 2500); times++ {
		if times > 100 {
			t.Fatal("ended again and again, it never comes to its end")
		}
	}
	if n := unknownIn(w, 1501, 2500); n > 0 {
		t.Errorf("%d are unknown", n)
	}
	t.Logf("there after %d times", times)
}
