package sheets

import (
	"errors"
	"fmt"
	"math/rand"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"sync"
	"testing"
)

// showing are the rows of an area that are not hidden, after a command.
func showing(t *testing.T, w *Workbook, a Area) []int {
	fs, err := w.Filters(a.Sheet)
	if err != nil {
		t.Fatal(err)
	}
	for _, f := range fs {
		if f.Area == a {
			return f.Rows
		}
	}
	t.Fatalf("no filter over %v, but %v", a, fs)
	return nil
}

func reopened(t *testing.T, w *Workbook) *Workbook {
	data, err := w.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	again, err := Open(w.Name(), data)
	if err != nil {
		t.Fatal(err)
	}
	return again
}

// looksNow is what a filter may change of a sheet's look.
func looksNow(t *testing.T, w *Workbook, sheet string) string {
	v, err := w.View(sheet)
	if err != nil {
		t.Fatal(err)
	}
	return fmt.Sprintf("%v %v %+v %+v %+v %+v", v.Filter, v.RestHidden, v.Rows, v.Cols, v.Tables, v.Merged)
}

func words(cs []Condition) (out []string) {
	for _, c := range cs {
		out = append(out, c.Words)
	}
	return out
}

// What is asked of a workbook is what the commands do: the rows a filter shows, or its
// refusal; the lines a button offers, each found by its word; the order of a sort.
func TestAskedAsRun(t *testing.T) {
	filtered, refused, chosen, ordered, said, unsaid := 0, 0, 0, 0, 0, 0
	for i, file := range books(t) {
		if raceSlow > 1 && i%6 != 0 {
			continue
		}
		w := opened(t, file)
		if w == nil {
			continue
		}
		name, r := filepath.Base(file), rand.New(rand.NewSource(int64(i)))
		names := w.Sheets()
		if len(names) > 6 {
			r.Shuffle(len(names), func(a, b int) { names[a], names[b] = names[b], names[a] })
			names = names[:6]
		}
		for _, sheet := range names {
			u := w.Used(sheet)
			if u.Row2 < 2 {
				continue
			}
			// The words of each filter there, which give the rows it would show.
			has, err := w.Filters(sheet)
			if err != nil {
				t.Fatal(err)
			}
			for _, f := range has {
				own, err := w.Filter(f.Area.String(), f.Conditions...)
				if err != nil {
					t.Logf("%s: %v by %v: %v", name, f.Area, f.Conditions, err)
					continue
				}
				if slices.Contains(words(f.Conditions), "") {
					unsaid++
					continue
				}
				var plain []Condition
				for _, c := range f.Conditions {
					plain = append(plain, Condition{Words: c.Words})
					said++
				}
				if by, err := w.Filter(f.Area.String(), plain...); err != nil || !slices.Equal(by.Rows, own.Rows) {
					t.Errorf("%s: %v by %q: %v, not the rows of the choices themselves", name, f.Area, words(plain), err)
				}
			}
			for _, target := range []string{Area{Sheet: sheet, Row1: 1, Col1: 1, Row2: MaxRows, Col2: MaxCols}.String(), Area{sheet, u.Row1, u.Col1, u.Row2, u.Col2}.String()} {
				var conds []Condition
				for range 1 + r.Intn(3) {
					col := u.Col1 + r.Intn(u.Col2-u.Col1+1)
					letter := strings.TrimRight(strings.SplitAfter(Place{"S", 1, col}.String(), "!")[1], "1")
					list, err := w.Choices(target, letter, conds...)
					if err != nil || len(list) == 0 || slices.ContainsFunc(conds, func(c Condition) bool { return strings.HasPrefix(c.Words, letter+" ") }) {
						continue
					}
					// Each line by its word.
					for _, at := range r.Perm(len(list))[:min(len(list), 3)] {
						c := list[at]
						if c.Word == "" {
							continue
						}
						f, err := w.Filter(target, append(slices.Clip(conds), Condition{Words: letter + " in " + c.Word})...)
						if err != nil || len(f.Rows) != c.Rows {
							t.Errorf("%s: %s by %q, %s in %s: %v (%v), and the list has %+v", name, target, words(conds), letter, c.Word, f, err, c)
						}
						chosen++
					}
					var in []string
					for _, at := range r.Perm(len(list))[:1+r.Intn(len(list))] {
						if list[at].Word != "" {
							in = append(in, list[at].Word)
						}
					}
					switch {
					case r.Intn(4) == 0:
						conds = append(conds, Condition{Words: letter + " " + []string{"not blank", "top 3", "above average", "> 5", "contains a", "< 2 or > 100", "blank"}[r.Intn(7)]})
					case len(in) > 0:
						conds = append(conds, Condition{Words: letter + " in " + strings.Join(in, ", ")})
					}
				}
				f, err := w.Filter(target, conds...)
				if len(conds) > 0 {
					c, ran := w.Run(Cmd(append([]string{"filter", target, "--replace"}, words(conds)...)...))
					var no *Err
					switch {
					case ran == nil && err == nil:
						filtered++
						if rows := showing(t, c.After, f.Area); !slices.Equal(rows, f.Rows) {
							t.Errorf("%s: %s by %q shows %v, and the answer was %v", name, target, words(conds), rows, f.Rows)
						}
						if held, read := looksNow(t, c.After, sheet), looksNow(t, reopened(t, c.After), sheet); held != read {
							t.Errorf("%s: %s by %q: held, it looks\n%s\nand read back\n%s", name, target, words(conds), held, read)
						}
						if cellsOf(w, f.Area) != cellsOf(c.After, f.Area) {
							continue // a SUBTOTAL among them, which the filter itself changes
						}
						// What the file now has says itself.
						fs, _ := c.After.Filters(sheet)
						fs = slices.DeleteFunc(fs, func(x Filter) bool { return x.Area != f.Area })
						if by, err := c.After.Filter(target, fs[0].Conditions...); err != nil || !slices.Equal(by.Rows, f.Rows) {
							t.Errorf("%s: %s by %q, asked again by %+v: %v", name, target, words(conds), fs[0].Conditions, err)
						}
						for _, x := range fs[0].Conditions {
							if x.Words == "" {
								t.Errorf("%s: %s by %q: %s has no words", name, target, words(conds), x.Says)
							}
							said++
						}
						for _, n := range f.Notes {
							if !strings.Contains(c.Said[0].Text, n) {
								t.Errorf("%s: %s by %q: the command does not say %q", name, target, words(conds), n)
							}
						}
					case err == nil:
						if !strings.Contains(ran.Error(), "a sheet has one") {
							t.Logf("%s: %s by %q is answered, and refused: %v", name, target, words(conds), ran)
						}
						refused++
					case !errors.As(ran, &no) || no.Error() != err.Error():
						t.Errorf("%s: %s by %q: asked: %v; run: %v", name, target, words(conds), err, ran)
					default:
						refused++
					}
				}
				// The order.
				var keys []string
				for _, k := range r.Perm(u.Col2 - u.Col1 + 1)[:1+r.Intn(min(2, u.Col2-u.Col1+1))] {
					letter := strings.TrimRight(strings.SplitAfter(Place{"S", 1, u.Col1 + k}.String(), "!")[1], "1")
					keys = append(keys, letter+[]string{"", ":desc"}[r.Intn(2)])
				}
				order, err := w.Order(target, nil, keys...)
				c, ran := w.Run(Cmd(append([]string{"sort", target}, keys...)...))
				if err != nil && ran == nil {
					t.Errorf("%s: the order of %s by %q: %v, and it sorts", name, target, keys, err)
				}
				if err != nil || ran != nil {
					continue
				}
				ordered++
				first := slices.Min(order)
				for i, row := range order {
					if to, ok := c.Way.To(Place{sheet, row, u.Col1}); !ok || to.Row != first+i {
						t.Errorf("%s: %s by %q: row %d goes to %v, and the order has it at %d", name, target, keys, row, to, first+i)
						break
					}
				}
				if f != nil && len(f.Rows) > 0 && f.Rows[0] >= first && f.Rows[len(f.Rows)-1] <= slices.Max(order) {
					some, err := w.Order(target, f.Rows, keys...)
					if back := slices.Sorted(slices.Values(some)); err != nil || !slices.Equal(back, f.Rows) {
						t.Errorf("%s: %s by %q: the order of %v is %v (%v)", name, target, keys, f.Rows, some, err)
					}
				}
			}
		}
	}
	t.Logf("%d filters, %d refused; %d lines; %d orders; %d conditions of files in words, %d filters not", filtered, refused, chosen, ordered, said, unsaid)
	if raceSlow == 1 && (filtered < 100 || chosen < 300 || ordered < 60 || said < 100) {
		t.Error("too few to tell")
	}
}

func asks(t *testing.T, name, rows string) *Workbook {
	w, err := New(name)
	if err != nil {
		t.Fatal(err)
	}
	target := "S!A1"
	if strings.HasSuffix(name, ".csv") {
		target = "A1"
	}
	c, err := w.Run(Command{Words: []string{"write", target}, Input: rows})
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

const fruit = "Name\tState\tUnits\tDue\nash\tOpen\t5\t2026-03-05\nbay\topen\t12\t2026-03-05\ncob\tHeld\t7\t2026-04-01\ndun\t\t9\t2026-03-09\nelm\tDone, sent\t5\t\n"

// The same questions of a .csv file, and of a workbook.
func TestAsked(t *testing.T) {
	for _, name := range []string{"t.xlsx", "t.csv"} {
		w := asks(t, name, fruit)
		sheet := w.Sheets()[0]
		is := func(what string, got any, err error, want string) {
			t.Helper()
			if s := fmt.Sprintf("%v", got); err != nil && err.Error() != want || err == nil && s != want {
				t.Errorf("%s: %s: %s (%v), not %s", name, what, s, err, want)
			}
		}
		rows := func(f *Filter, err error) (any, error) {
			if err != nil {
				return nil, err
			}
			return fmt.Sprint(f.Area, f.Rows), nil
		}
		got, err := rows(w.Filter("", Condition{Words: "State = Open"}, Condition{Words: "Units > 5"}))
		is("filter", got, err, sheet+"!A1:D6 [3]")
		got, err = rows(w.Filter(sheet))
		is("no condition", got, err, sheet+"!A1:D6 [2 3 4 5 6]")
		got, err = rows(w.Filter(sheet+"!B1:C6", Condition{Words: "C top 2"}))
		is("a range", got, err, sheet+"!B1:C6 [3 5]")
		_, err = w.Filter(sheet, Condition{Words: "Colour = red"})
		is("no such column", nil, err, `"Colour = red" starts with no column of the filter; they are: Name, State, Units, Due`)
		_, err = w.Filter(sheet, Condition{})
		is("no words", nil, err, `a condition needs its words, like "Units > 100"`)
		list, err := w.Choices(sheet, "State", Condition{Words: "Units < 12"}, Condition{Words: "State = Held"})
		is("choices", list, err, `[{Done, sent 1 "Done, sent" false false} {Held 1 Held false false} {Open 1 Open false false} { 1 blank false true}]`)
		list, err = w.Choices(sheet, "Due")
		is("days", list, err, `[{2026-03-05 2 2026-03-05 true false} {2026-03-09 1 2026-03-09 true false} {2026-04-01 1 2026-04-01 true false} { 1 blank false true}]`)
		order, err := w.Order(sheet, nil, "Units:desc", "Name")
		is("order", order, err, "[3 5 4 2 6]")
		order, err = w.Order(sheet, []int{6, 2, 3}, "Units")
		is("order of some", order, err, "[6 2 3]")
		_, err = w.Order(sheet, []int{9}, "Units")
		is("a row outside", nil, err, "row 9 is outside "+sheet+"!A2:D6")
		_, err = w.Order(sheet, nil)
		is("no key", nil, err, "name the columns to order by, like Price:desc")
		if fs, err := w.Filters(sheet); err != nil || len(fs) != 0 {
			t.Errorf("%s has filters: %v, %v", name, fs, err)
		}
	}
}

// Versions share what is worked out of columns, and each answers for its own cells,
// whatever is asked at once.
func TestAskedOfVersions(t *testing.T) {
	first := asks(t, "t.xlsx", fruit)
	versions := []*Workbook{first}
	for i := range 6 {
		c, err := versions[i].Run(Cmd("set", fmt.Sprintf("S!C%d", 2+i%5), fmt.Sprint(100+i)))
		if err != nil {
			t.Fatal(err)
		}
		versions = append(versions, c.After)
	}
	want := make([]string, len(versions))
	ask := func(w *Workbook) string {
		f, err := w.Filter("S", Condition{Words: "Units >= 9"})
		if err != nil {
			return err.Error()
		}
		order, _ := w.Order("S", f.Rows, "Units:desc")
		list, _ := w.Choices("S", "Units")
		return fmt.Sprint(f.Rows, order, list)
	}
	for i, w := range versions {
		data, err := w.Bytes()
		if err != nil {
			t.Fatal(err)
		}
		alone, err := Open("t.xlsx", data)
		if err != nil {
			t.Fatal(err)
		}
		want[i] = ask(alone)
	}
	var wg sync.WaitGroup
	for n := range 8 {
		wg.Go(func() {
			for k := range 40 {
				i := (n*3 + k*5) % len(versions)
				if got := ask(versions[i]); got != want[i] {
					t.Errorf("version %d says %s, not %s", i, got, want[i])
				}
			}
		})
	}
	wg.Wait()
}

// A workbook with formulas that have no result in the file is asked by several at
// once, and while it is read.
func TestAskedWhileRead(t *testing.T) {
	data, err := os.ReadFile("internal/xlsx/testdata/noresults.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	for _, open := range []func(string, []byte) (*Workbook, error){Open, Begin} {
		w, err := open("noresults.xlsx", data)
		if err != nil {
			t.Fatal(err)
		}
		said := make([]string, 6)
		var wg sync.WaitGroup
		for i := range said {
			wg.Go(func() {
				for _, sheet := range w.Sheets() {
					order, err := w.Order(sheet, nil, "B")
					list, err2 := w.Choices(sheet, "B")
					said[i] += fmt.Sprint(order, err, list, err2)
				}
			})
		}
		wg.Wait()
		if len(slices.Compact(slices.Clone(said))) != 1 {
			t.Errorf("they differ: %q", said)
		}
	}
}
