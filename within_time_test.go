package sheets

import (
	"context"
	"errors"
	"fmt"
	"strings"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/testwork"
	"github.com/eemax/sheets/internal/work"
)

// slowBook has a column of formulas that take long by nature, each looking at every row
// for a comparison no index helps with. raw: they have no results in the file.
func slowBook(t testing.TB, rows int, raw bool) *Workbook {
	t.Helper()
	var in strings.Builder
	for i := 1; i <= rows; i++ {
		fmt.Fprintf(&in, "%d\ttext %d of some length\t%d\n", i, i*7919%rows, i*31%rows)
	}
	w, err := New("Slow.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()})
	if err != nil {
		t.Fatal(err)
	}
	if !raw {
		return c.After
	}
	b, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	b = editPart(t.(*testing.T), b, "xl/worksheets/sheet1.xml", func(s string) string {
		parts := strings.Split(s, "</row>")
		for i := range rows {
			parts[i] += fmt.Sprintf(`<c r="E%d"><f>%s</f></c>`, i+1, slowFormula(rows, i+1))
		}
		return strings.Join(parts, "</row>")
	})
	w, err = Open("Slow.xlsx", b)
	if err != nil {
		t.Fatal(err)
	}
	return w
}

func slowFormula(rows, row int) string {
	return fmt.Sprintf(`SUMPRODUCT((LEN($B$1:$B$%d)+$C$1:$C$%d&gt;C%d)*(MOD($C$1:$C$%d,7)=MOD(C%d,7)))`, rows, rows, row, rows, row)
}

func slowRun(rows int) Command {
	return Cmd("set", fmt.Sprintf("S!E1:E%d", rows), "="+strings.ReplaceAll(slowFormula(rows, 1), "&gt;", ">"))
}

// A program that ends what it asked for has its workbook back within a tenth of a second,
// and the processor soon after.
func TestWithinAtOnce(t *testing.T) {
	const rows = 5000
	plain, raw := slowBook(t, rows, false), slowBook(t, rows, true)
	all := Area{"S", 1, 1, rows, 5}
	for name, call := range map[string]func() (any, error){
		"Run":   func() (any, error) { return plain.Run(slowRun(rows)) },
		"Cell":  func() (any, error) { return raw.Cell(Place{"S", 9, 5}).Number, waitAll(raw, all) },
		"Cells": func() (any, error) { return nil, waitAll(raw, all) },
		"check": func() (any, error) { return raw.Run(Cmd("check")) },
		"a query without end": func() (any, error) {
			return Query(`WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n) SELECT count(*) FROM n`, map[string]*Workbook{"w": plain})
		},
		"a script without end": func() (any, error) {
			return plain.Run(Command{Words: []string{"script"}, Input: "function main(workbook) { for (;;) {} }"})
		},
	} {
		t.Run(name, func(t *testing.T) {
			ctx, cancel := context.WithCancel(context.Background())
			defer cancel()
			var at time.Time
			time.AfterFunc(300*time.Millisecond, func() { at = time.Now(); cancel() })
			_, err := Within(ctx, call)
			took := time.Since(at)
			if !errors.Is(err, ErrEnded) {
				t.Fatalf("it was over before it was ended, or refused: %v", err)
			}
			if took > 100*time.Millisecond {
				t.Errorf("ended, it came back after %v", took)
			}
			for work.Ending() > 0 {
				time.Sleep(time.Millisecond)
				if time.Since(at) > 5*time.Second {
					t.Fatal("5 s after the end it is still at work")
				}
			}
			t.Logf("back after %v, still after %v", took, time.Since(at))
			start := time.Now()
			if c := plain.Cell(Place{"S", 7, 1}); c.Number != 7 {
				t.Errorf("the workbook has %v where 7 stands", c)
			}
			if d := time.Since(start); d > 100*time.Millisecond {
				t.Errorf("the next question took %v", d)
			}
		})
	}
}

func waitAll(w *Workbook, a Area) error {
	for range w.Cells(a) {
	}
	return w.Fault()
}

// What there was no time for stays unknown, and says so, without being tried again by
// every question about it, by the next Run or by the one after. With more time it is there.
func TestLeftOutStaysOut(t *testing.T) {
	const rows = 1500
	slower := time.Duration(1)
	if raceSlow > 1 {
		slower = 3 // the changes alone take five seconds then; worked out again, each takes 15 more
	}
	short := WithTime(context.Background(), 100*time.Millisecond)
	w := slowBook(t, rows, false)
	c, err := Within(short, func() (*Change, error) { return w.Run(slowRun(rows)) })
	if err != nil {
		t.Fatal(err)
	}
	look := func(w *Workbook) (unknown int, first Place) {
		t.Helper()
		start := testwork.CPU()
		for p, c := range w.Cells(Area{"S", 1, 1, rows, 5}) {
			if c.Unknown {
				if unknown++; unknown == 1 {
					first = p
				}
			}
		}
		if unknown > 0 {
			if c := w.Cell(first); !c.Unknown || c.Formula == "" {
				t.Errorf("%s is %v", first, c)
			}
			if says, from := w.Why(first); !strings.Contains(says, "not computed in the time allowed") || from != first {
				t.Errorf("%s is unknown for %q of %s", first, says, from)
			}
		}
		v, err := w.View("S")
		if err != nil {
			t.Fatal(err)
		}
		for range v.Seen(Area{"S", 1, 1, rows, 5}) {
		}
		if d := testwork.CPU() - start; d > slower*2*time.Second {
			t.Errorf("looking at it took %v: what was left out is worked out again", d)
		}
		return unknown, first
	}
	n, at := look(c.After)
	if n == 0 || n >= rows {
		t.Fatalf("%d of %d formulas had no time: the test needs some", n, rows)
	}
	said := false
	for _, x := range c.Cells() {
		if x.Place == at {
			said = x.After.Unknown
		}
	}
	if !said || !strings.Contains(c.Report(), "not computed in the time allowed") {
		t.Errorf("the change does not say it of %s: %.400s", at, c.Report())
	}
	// Typing goes on as in any workbook of the size.
	start := testwork.CPU()
	next := c.After
	for i, cmd := range []Command{Cmd("set", "S!H1", "5"), Cmd("style", "S!H1", "bold"), Cmd("rows", "insert", "S!2")} {
		c, err := next.Run(cmd)
		if err != nil {
			t.Fatal(err)
		}
		if n2, _ := look(c.After); i < 2 && n2 != n {
			t.Errorf("after %s %d are unknown, not %d", cmd, n2, n)
		}
		if i < 2 {
			next = c.After
		}
	}
	if d := testwork.CPU() - start; d > slower*5*time.Second {
		t.Errorf("three changes took %v", d)
	}
	if err := next.state.AsWritten(); err != nil {
		t.Errorf("its file is not what memory has: %v", err)
	}
	// Once more, with time: for this workbook, and for good.
	long := WithTime(context.Background(), time.Hour)
	if _, err := Within(long, func() (int, error) { return 0, waitAll(next, Area{"S", 1, 1, rows, 5}) }); err != nil {
		t.Fatal(err)
	}
	if n, _ := look(next); n > 0 {
		t.Errorf("given an hour, %d are unknown still", n)
	}
	fixed, err := Within(long, func() (*Change, error) { return c.After.Run(Cmd("check", "--fix")) })
	if err != nil {
		t.Fatal(err)
	}
	if n, at := look(fixed.After); n > 0 {
		says, _ := fixed.After.Why(at)
		t.Errorf("fixed, %d are unknown still: %s", n, says)
	}
	b, err := fixed.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	if n, _ := look(mustOpen(t, b)); n > 0 {
		t.Errorf("%d are not in the file", n)
	}
}

// A program hears how far a calculation is, in its own goroutine and in order.
func TestProgress(t *testing.T) {
	const rows = 2000
	for name, w := range map[string]*Workbook{"Run": slowBook(t, rows, false), "Cells": slowBook(t, rows, true)} {
		over, last, heard := false, 0, 0 // no lock: -race tells if it is called from elsewhere
		ctx := WithProgress(WithTime(context.Background(), time.Hour), func(done, of int) {
			if over || of != rows || done < last || done > of {
				t.Errorf("%s: %d of %d after %d, over %v", name, done, of, last, over)
			}
			last, heard = done, heard+1
		})
		_, err := Within(ctx, func() (int, error) {
			if name == "Run" {
				_, err := w.Run(slowRun(rows))
				return 0, err
			}
			return 0, waitAll(w, Area{"S", 1, 1, rows, 5})
		})
		over = true
		if err != nil {
			t.Fatal(err)
		}
		if heard < 3 || last == 0 {
			t.Errorf("%s: heard %d times, up to %d", name, heard, last)
		}
	}
}
