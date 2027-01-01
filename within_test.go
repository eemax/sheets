package sheets

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"math/rand"
	"os"
	"reflect"
	"runtime"
	"slices"
	"strconv"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/work"
)

// workBook is a workbook that every call has something to do on: formulas whose results
// the file has, and on Raw some it has not.
func workBook(t *testing.T, rows int) (data []byte) {
	t.Helper()
	var in strings.Builder
	in.WriteString("Key\tUnits\tSum\tTwice\n")
	for i := 2; i <= rows; i++ {
		fmt.Fprintf(&in, "k%d\t%d\t=SUMIF($A$2:$A$%d,A%d,$B$2:$B$%d)\t=IF(COUNTIF($A$2:$A$%d,A%d)>1,\"Yes\",\"No\")\n", i*7%(rows/2), i%97, rows, i, rows, rows, i)
	}
	w, err := New("Work.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Command{Words: []string{"write", "S!A1"}, Input: in.String()}, Cmd("cond", "S!B2:B50", "> 50", "color=red"), Cmd("sheet", "add", "Raw"))
	if err != nil {
		t.Fatal(err)
	}
	b, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	// As openpyxl writes them: without results.
	var raw strings.Builder
	raw.WriteString("<sheetData>")
	for i := 1; i <= rows; i++ {
		fmt.Fprintf(&raw, `<row r="%d"><c r="A%d"><f>COUNTIF(S!$A$2:$A$%d,S!A%d)+SUM(S!$B$2:B%d)</f></c></row>`, i, i, rows, i, i+1)
	}
	raw.WriteString("</sheetData>")
	return editPart(t, b, "xl/worksheets/sheet2.xml", func(s string) string {
		for _, none := range []string{"<sheetData></sheetData>", "<sheetData/>"} {
			s = strings.Replace(s, none, raw.String(), 1)
		}
		return s
	})
}

// theWork is what the calls are made on, new for each.
type theWork struct {
	w    *Workbook
	c, d *Change // one of its cells, and one beside that
	h    *History
	data []byte
	hist []byte
}

func workOn(data []byte) (x *theWork, err error) {
	x = &theWork{data: data}
	if x.w, err = Open("Work.xlsx", data); err != nil {
		return nil, err
	}
	if x.c, err = x.w.Run(Cmd("set", "S!B5", "12"), Cmd("rows", "insert", "S!9")); err != nil {
		return nil, err
	}
	if x.d, err = x.c.After.Run(Cmd("set", "S!B40", "=SUMIF(A2:A60,A3,B41:B99)")); err != nil {
		return nil, err
	}
	if x.h, err = NewHistory(x.w).Then(x.c); err != nil {
		return nil, err
	}
	if x.h, err = x.h.Then(x.d); err != nil {
		return nil, err
	}
	x.hist, err = json.Marshal(x.h)
	return x, err
}

// saidOf writes an answer out, to compare it with another.
func saidOf(some ...any) string {
	var out strings.Builder
	for _, x := range some {
		switch x := x.(type) {
		case error:
			out.WriteString("error " + x.Error())
		case *Workbook:
			for _, s := range x.Sheets() {
				out.WriteString(cellsOf(x, x.Used(s)))
			}
		case *Change:
			out.WriteString(saidOf(x.Said, x.After, x.Report()))
		case *View:
			fmt.Fprintf(&out, "%+v", fieldsOf(x))
		default:
			fmt.Fprintf(&out, "%+v", x)
		}
		out.WriteString("\n")
	}
	return out.String()
}

func both[A any](a A, err error) string {
	if err != nil {
		return saidOf(err)
	}
	return saidOf(a)
}

// workCalls are the calls that may take long, by their names: everything exported is
// here, or among those that only look something up (TestWithinKnowsAll).
var workCalls = map[string]func(x *theWork) string{
	"Open":  func(x *theWork) string { return both(Open("Work.xlsx", x.data)) },
	"Begin": func(x *theWork) string { return both(Begin("Work.xlsx", x.data)) },
	"New":   func(x *theWork) string { return both(New("Work.xlsx")) },
	"Query": func(x *theWork) string {
		return askedOf(x, "SELECT count(*), sum(a.Sum) FROM w.S a, w.S b WHERE a.Units<b.Units")
	},
	"Parse":     func(x *theWork) string { return both(Parse("set S!A1 5\nset S!A2 6")) },
	"Functions": func(x *theWork) string { return saidOf(Functions()) },
	"OpenHistory": func(x *theWork) string {
		h, err := OpenHistory(x.w, x.hist)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(h.Now())
	},
	"Workbook.Run": func(x *theWork) string {
		return both(x.w.Run(Cmd("set", "S!A3", "k1"), Cmd("sort", "S!A1:D60", "Units"), Cmd("check", "--fix")))
	},
	"Workbook.Settle": func(x *theWork) string {
		as, err := x.w.Settle()
		if err != nil {
			return saidOf(err)
		}
		return cellsOf(as, as.Used("Raw"))
	},
	"Workbook.Bytes": func(x *theWork) string { return both(x.d.After.Bytes()) },
	"Workbook.As": func(x *theWork) string {
		as, said, err := x.w.As("s.csv", "--sheet", "S")
		if err != nil {
			return saidOf(err)
		}
		return saidOf(as, said)
	},
	"Workbook.CSV": func(x *theWork) string {
		w, err := Open("Costs.csv", []byte("Item;Price\nCap;1,5\n"))
		if err != nil {
			return saidOf(err)
		}
		csv, err := w.CSV()
		if err != nil {
			return saidOf(err)
		}
		field, ok := csv.Field(2, 2)
		return saidOf(csv.DecimalComma, csv.Row(2), field, ok)
	},
	"Workbook.AsLike": func(x *theWork) string {
		csv, err := Open("s.csv", []byte("Key;Units;Sum;Twice\r\nk1;1,5;2;No\r\n"))
		if err != nil {
			return saidOf(err)
		}
		as, said, err := x.w.AsLike(csv, "--sheet", "S")
		if err != nil {
			return saidOf(err)
		}
		return saidOf(as, said)
	},
	"Workbook.Cell":  func(x *theWork) string { return saidOf(x.w.Cell(Place{"Raw", 50, 1})) },
	"Workbook.Cells": func(x *theWork) string { return cellsOf(x.w, x.w.Used("Raw")) },
	"Workbook.Sheets": func(x *theWork) string {
		w, err := Begin("Work.xlsx", x.data)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(w.Sheets())
	},
	"Workbook.Used": func(x *theWork) string { return saidOf(x.w.Used("S")) },
	"Workbook.Wait": func(x *theWork) string {
		w, err := Begin("Work.xlsx", x.data)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(fmt.Sprint(w.Wait()), w)
	},
	"Workbook.Has":     func(x *theWork) string { return saidOf(x.w.Has(Area{"S", 1, 1, 90, 4})) },
	"Workbook.First":   func(x *theWork) string { return both(x.w.First("S")) },
	"Workbook.View":    func(x *theWork) string { return both(x.w.View("S")) },
	"Workbook.Pivots":  func(x *theWork) string { return both(x.w.Pivots()) },
	"Workbook.Ready":   func(x *theWork) string { x.w.Ready(); return "" },
	"Workbook.Reads":   func(x *theWork) string { return saidOf(x.w.Reads(Place{"S", 5, 3})) },
	"Workbook.ReadBy":  func(x *theWork) string { return saidOf(x.w.ReadBy(Place{"S", 5, 1})) },
	"Workbook.Why":     func(x *theWork) string { return saidOf(x.w.Why(Place{"Raw", 60, 1})) },
	"Workbook.Choices": func(x *theWork) string { return both(x.w.Choices("S!A1:D90", "Sum")) },
	"Workbook.Filter": func(x *theWork) string {
		f, err := x.w.Filter("S!A1:D90", Condition{Words: "Sum > 50"})
		if err != nil {
			return saidOf(err)
		}
		f.of = nil
		return saidOf(*f)
	},
	"Workbook.Filters":   func(x *theWork) string { return both(x.w.Filters("S")) },
	"Workbook.ChoicesIn": func(x *theWork) string { return both(x.w.ChoicesIn("sv", "S!A1:D90", "Sum")) },
	"Workbook.OrderIn":   func(x *theWork) string { return both(x.w.OrderIn("sv", "S!A1:D90", "Sum")) },
	"Workbook.Order":     func(x *theWork) string { return both(x.w.Order("S!A1:D90", "Sum")) },
	"Filter.OrderIn": func(x *theWork) string {
		f, err := x.w.Filter("S!A1:D90", Condition{Words: "Sum > 50"})
		if err != nil {
			return saidOf(err)
		}
		return both(f.OrderIn("da", "Units"))
	},
	"Filter.Order": func(x *theWork) string {
		f, err := x.w.Filter("S!A1:D90", Condition{Words: "Sum > 50"})
		if err != nil {
			return saidOf(err)
		}
		return both(f.Order("Units"))
	},
	"Change.Cells":    func(x *theWork) string { return saidOf(x.c.Cells()) },
	"Change.Report":   func(x *theWork) string { return x.c.Report() },
	"Change.Reads":    func(x *theWork) string { return saidOf(x.d.Reads()) },
	"Change.Restyled": func(x *theWork) string { return saidOf(x.d.Restyled()) },
	"Change.ToFinish": func(x *theWork) string { return saidOf(x.d.ToFinish()) },
	"Change.Again":    func(x *theWork) string { return both(x.d.Again(x.w, x.c.Way.Back())) },
	"History.Then": func(x *theWork) string {
		h, err := NewHistory(x.w).Then(x.c)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(h.Now())
	},
	"History.With": func(x *theWork) string {
		h, err := x.h.Without(1)
		if err == nil {
			h, err = h.With(1)
		}
		if err != nil {
			return saidOf(err)
		}
		return saidOf(h.Now())
	},
	"History.Without": func(x *theWork) string {
		h, err := x.h.Without(0)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(h.Now())
	},
	"History.WayTo": func(x *theWork) string {
		h, err := x.h.Without(0)
		if err != nil {
			return saidOf(err)
		}
		return saidOf(x.h.WayTo(h).Steps())
	},
	"History.MarshalJSON": func(x *theWork) string { return both(x.h.MarshalJSON()) },
	"View.Look": func(x *theWork) string {
		v, err := x.w.View("S")
		if err != nil {
			return saidOf(err)
		}
		return saidOf(v.Look(3, 2))
	},
	"View.Reach": func(x *theWork) string {
		v, err := x.w.View("S")
		if err != nil {
			return saidOf(err)
		}
		return saidOf(v.Reach())
	},
	"View.Seen": func(x *theWork) string {
		v, err := x.w.View("S")
		if err != nil {
			return saidOf(err)
		}
		var out strings.Builder
		for p, s := range v.Seen(Area{"S", 1, 1, 60, 4}) {
			fmt.Fprintf(&out, "%s %+v\n", p, s)
		}
		return out.String()
	},
}

func askedOf(x *theWork, sql string) string {
	a, err := Query(sql, map[string]*Workbook{"w": x.w})
	if err != nil {
		return saidOf(err)
	}
	return saidOf(a.Columns, a.Rows, a.Notes)
}

// Every method a workbook, a change, a history, a view and a filter have is ended in
// TestWithinEndsAll, or is known to only give what is there.
func TestWithinKnowsAll(t *testing.T) {
	there := setOfWords("Workbook.Name Workbook.Fault Change.Changed Change.UndoStep History.Now History.Changes")
	for _, x := range []any{&Workbook{}, &Change{}, &History{}, &View{}, &Filter{}} {
		of := reflect.TypeOf(x)
		for i := range of.NumMethod() {
			name := of.Elem().Name() + "." + of.Method(i).Name
			if workCalls[name] == nil && !there[name] {
				t.Errorf("%s: say how it is called in workCalls, so that it is ended there", name)
			}
		}
	}
}

func setOfWords(s string) map[string]bool {
	m := map[string]bool{}
	for _, w := range strings.Fields(s) {
		m[w] = true
	}
	return m
}

// Whatever is asked can be ended wherever it is: the program has an ErrEnded and nothing
// else, nothing stays locked or half made, and asked again there is the same answer as
// from a workbook nobody ended anything of.
func TestWithinEndsAll(t *testing.T) {
	data := workBook(t, 400)
	rounds := int(fromEnv("ROUNDS", 2))
	r := rand.New(rand.NewSource(fromEnv("SEED", 1)))
	names := make([]string, 0, len(workCalls))
	for name := range workCalls {
		names = append(names, name)
	}
	slices.Sort(names)
	for _, name := range names {
		call, seed := workCalls[name], r.Int63()
		t.Run(name, func(t *testing.T) {
			r := rand.New(rand.NewSource(seed))
			fresh := func() *theWork {
				x, err := workOn(data)
				if err != nil {
					t.Fatal(err)
				}
				return x
			}
			x := fresh()
			var polls atomic.Int64
			back := work.Polled(func() {
				if work.Now() != nil {
					polls.Add(1)
				}
			})
			want, err := Within(context.Background(), func() (string, error) { return call(x), nil })
			back()
			if err != nil {
				t.Fatal(err)
			}
			if strings.HasPrefix(want, "error ") && name != "Workbook.Filters" {
				t.Fatalf("it is refused: %s", want)
			}
			if n := polls.Load(); n > 0 {
				for range rounds {
					endedAt(t, call, fresh(), 1+r.Int63n(n), want)
				}
				endedAt(t, call, fresh(), 1, want)
				endedAt(t, call, fresh(), n, want)
			}
			done, cancel := context.WithCancel(context.Background())
			cancel()
			if _, err := Within(done, func() (string, error) { return call(x), nil }); !errors.Is(err, ErrEnded) || !errors.Is(err, context.Canceled) {
				t.Errorf("ended before it began: %v", err)
			}
		})
	}
}

// endedAt ends a call where it asks for the at-th time whether it is ended.
func endedAt(t *testing.T, call func(*theWork) string, x *theWork, at int64, want string) {
	t.Helper()
	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	var n atomic.Int64
	back := work.Polled(func() {
		if w := work.Now(); w != nil && n.Add(1) == at {
			cancel()
			<-work.Context().Done() // Within has ended it by then
		}
	})
	got, err := Within(ctx, func() (string, error) { return call(x), nil })
	if err == nil {
		back()
		if got != want { // work beside goes otherwise each time: it asked less often
			t.Errorf("not ended: %s", firstOf(got, want))
		}
		return
	}
	if !errors.Is(err, ErrEnded) || got != "" {
		t.Errorf("ended at %d: %v, %q", at, err, got)
	}
	for end := time.Now().Add(20 * time.Second); work.Ending() > 0; time.Sleep(time.Millisecond) {
		if time.Now().After(end) {
			b := make([]byte, 1<<20)
			t.Fatalf("ended at %d, and still at work\n%s", at, b[:runtime.Stack(b, true)])
		}
	}
	back()
	back2 := make(chan string, 1)
	go func() { back2 <- call(x) }()
	select {
	case again := <-back2:
		if again != want {
			t.Errorf("ended at %d, then asked again: %s", at, firstOf(again, want))
		}
	case <-time.After(time.Minute):
		b := make([]byte, 1<<20)
		t.Fatalf("ended at %d, and asked again it never comes\n%s", at, b[:runtime.Stack(b, true)])
	}
	for _, w := range []*Workbook{x.w, x.c.After, x.d.After} {
		if err := w.Fault(); err != nil {
			t.Errorf("ended at %d: %v", at, err)
		}
	}
}

func firstOf(got, want string) string {
	a, b := firstApart(got, want)
	return fmt.Sprintf("got %.300q, want %.300q", a, b)
}

func fromEnv(name string, or int64) int64 {
	if n, err := strconv.ParseInt(os.Getenv(name), 10, 64); err == nil {
		return n
	}
	return or
}
