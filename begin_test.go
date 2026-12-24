package sheets

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"math/rand"
	"os"
	"path/filepath"
	"reflect"
	"runtime"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/eemax/sheets/internal/xlsx"
)

// cellsOf is all that Cells says of an area.
func cellsOf(w *Workbook, a Area) string {
	var out strings.Builder
	for p, c := range w.Cells(a) {
		fmt.Fprintf(&out, "%v %q %+v\n", p, c.Shown(), c)
	}
	return out.String()
}

// Whatever is asked of a workbook while it is read, at whatever moment, is what it
// says once all is read, or said to be not known yet.
func TestBeginAsOpen(t *testing.T) {
	asked, partly := 0, 0
	for i, file := range books(t) {
		data, err := os.ReadFile(file)
		if err != nil {
			t.Fatal(err)
		}
		name := filepath.Base(file)
		whole, err := Open(name, data)
		if err != nil {
			continue
		}
		views := map[string]*View{}
		for _, s := range whole.Sheets() {
			views[s], _ = whole.View(s)
		}
		r := rand.New(rand.NewSource(int64(i)))
		back := xlsx.Pieces(200+r.Intn(1000), func(string) { time.Sleep(200 * time.Microsecond) })
		w, err := Begin(name, data)
		if err != nil {
			t.Fatalf("%s: %v", name, err)
		}
		if got := w.Sheets(); !reflect.DeepEqual(got, whole.Sheets()) {
			t.Errorf("%s has %q, not %q", name, got, whole.Sheets())
		}
		var wg sync.WaitGroup
		var mu sync.Mutex
		for who := range 4 {
			seed := r.Int63()
			wg.Go(func() {
				r := rand.New(rand.NewSource(seed))
				for range 6 {
					sheet := whole.Sheets()[r.Intn(len(whole.Sheets()))]
					row, col := 1+r.Intn(40), 1+r.Intn(8)
					a := Area{sheet, row, col, row + r.Intn(20), col + r.Intn(8)}
					bad := func(what string, got, want any) {
						t.Errorf("%s: %s of %v while it is read:\n%v\nafter:\n%v", name, what, a, got, want)
					}
					switch who {
					case 0:
						if got, want := cellsOf(w, a), cellsOf(whole, a); got != want {
							bad("cells", got, want)
						}
					case 1:
						had := w.Has(a)
						if got, want := w.Cell(Place{sheet, row, col}), whole.Cell(Place{sheet, row, col}); got != want {
							bad("a cell", got, want)
						}
						if had && !w.Has(a) {
							t.Errorf("%s: %v was there, and is not", name, a)
						}
					case 2:
						v, err := w.First(sheet)
						want := views[sheet]
						if err != nil || want == nil {
							if (want == nil) != (err != nil) {
								bad("the first look", err, want == nil)
							}
							continue
						}
						if said := firstAgainst(v, want, a); said != "" {
							t.Errorf("%s: %s, first read to %d: %s", name, sheet, v.Read, said)
						}
						mu.Lock()
						if asked++; v.Read > 0 {
							partly++
						}
						mu.Unlock()
					case 3:
						v, err := w.View(sheet)
						if want := views[sheet]; err == nil && want != nil && told(v) != told(want) {
							bad("the look", told(v), told(want))
						}
					}
				}
			})
		}
		wg.Wait()
		if err := w.Wait(); err != nil {
			t.Errorf("%s: %v", name, err)
		}
		if err := sameView(whole, w); err != nil {
			t.Errorf("%s: %v", name, err)
		}
		back()
	}
	t.Logf("%d first looks, %d at a sheet still being read", asked, partly)
	if partly < 10 {
		t.Errorf("only %d of %d first looks were at a sheet still being read", partly, asked)
	}
}

// firstAgainst compares a first look with the look of the whole.
func firstAgainst(v, want *View, a Area) string {
	if v.Read == 0 {
		if x, y := told(v), told(want); x != y {
			return "it is\n" + x + "\nand not\n" + y
		}
		return ""
	}
	x, y := fieldsOf(v), fieldsOf(want)
	x.Read = 0
	// Not known yet, as First says.
	for _, some := range []any{x.Merged, x.Links, x.Validations, x.Sparklines, x.Rules, x.Charts, x.Drawings, x.Notes} {
		if reflect.ValueOf(some).Len() > 0 {
			return fmt.Sprintf("it has %v", some)
		}
	}
	y.Merged, y.Links, y.Validations, y.Sparklines, y.Rules, y.Charts, y.Drawings, y.Notes = nil, nil, nil, nil, nil, nil, nil, nil
	y.Filter = Area{}
	to := func(rows []Lines) (out []Lines) {
		for _, l := range rows {
			if l.To = min(l.To, v.Read); l.From <= l.To {
				out = append(out, l)
			}
		}
		return out
	}
	y.Rows = to(y.Rows)
	if !x.ProtectedUnread || x.Protected {
		return "it says that the sheet is protected or not"
	}
	x.ProtectedUnread, y.Protected = false, false
	if p, q := told(x), told(y); p != q {
		return "it is\n" + p + "\nand not\n" + q
	}
	for row := a.Row1; row <= a.Row2; row++ {
		for col := a.Col1; col <= a.Col2; col++ {
			if p, q := v.Look(row, col), want.Look(row, col); p != q {
				return fmt.Sprintf("row %d, column %d looks like %+v, not %+v", row, col, p, q)
			}
		}
	}
	for p, s := range v.Seen(Area{v.Sheet, 1, 1, min(3, v.Read), 5}) {
		if s.Look != want.Look(p.Row, p.Col) || s.Why == "" {
			return fmt.Sprintf("%v is seen as %+v", p, s)
		}
	}
	return ""
}

// fieldsOf is a view with what it says alone.
func fieldsOf(v *View) *View {
	out := &View{}
	from, to := reflect.ValueOf(v).Elem(), reflect.ValueOf(out).Elem()
	for i := range from.NumField() {
		if from.Type().Field(i).IsExported() {
			to.Field(i).Set(from.Field(i))
		}
	}
	return out
}

// longBook is a workbook of n rows, whose sheet ends as given.
func longBook(t *testing.T, n int, end string) []byte {
	t.Helper()
	w, err := New("Long.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(Command{Words: []string{"write", "Stock!A1"}, Input: "Code\tUnits\nA\t1\n"}, Cmd("sheet", "add", "Other"), Cmd("set", "Other!A1", "7", "Stock!D2", "=B2*2"))
	if err != nil {
		t.Fatal(err)
	}
	data, err := c.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	return editPart(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
		at := strings.Index(s, "</sheetData>")
		var b strings.Builder
		for i := range n {
			fmt.Fprintf(&b, `<row r="%d"><c r="A%d" t="inlineStr"><is><t>P%d</t></is></c><c r="B%d"><v>%d</v></c></row>`, i+3, i+3, i, i+3, i%90)
		}
		return s[:at] + b.String() + end + s[at:]
	})
}

func editPart(t *testing.T, data []byte, part string, edit func(string) string) []byte {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	var out bytes.Buffer
	zw := zip.NewWriter(&out)
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			t.Fatal(err)
		}
		b, err := io.ReadAll(r)
		if err != nil {
			t.Fatal(err)
		}
		if f.Name == part {
			b = []byte(edit(string(b)))
		}
		w, err := zw.Create(f.Name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := w.Write(b); err != nil {
			t.Fatal(err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	return out.Bytes()
}

// held is a reading stopped after its first pieces, until go on is called.
func held(t *testing.T, pieces int) (goOn func()) {
	gate, n := make(chan struct{}), map[string]int{}
	var mu sync.Mutex
	back := xlsx.Pieces(4000, func(sheet string) {
		mu.Lock()
		n[sheet]++
		stop := n[sheet] > pieces
		mu.Unlock()
		if stop {
			<-gate
		}
	})
	var once sync.Once
	goOn = func() { once.Do(func() { close(gate) }) }
	t.Cleanup(func() { goOn(); back() })
	return goOn
}

// The first rows are there while the rest is not, and that is said of the rest.
func TestBeginHeld(t *testing.T) {
	data := longBook(t, 3000, "")
	goOn := held(t, 4)
	w, err := Begin("Long.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	if got := fmt.Sprint(w.Sheets()); got != "[Stock Other]" {
		t.Errorf("sheets %s", got)
	}
	v, err := w.First("stock")
	if err != nil || v.Read < 20 || v.Read > 1000 {
		t.Fatalf("read to %d, %v", v.Read, err)
	}
	top := Area{"Stock", 1, 1, 20, 3}
	if !w.Has(top) || w.Has(Area{"Stock", 1, 1, 2900, 4}) || w.Has(Area{"Stock", 2900, 1, 2900, 1}) {
		t.Error("what is there is not told from what is not")
	}
	// The file was changed by another program since sheets worked it out.
	if w.Has(Area{"Stock", 2, 4, 2, 4}) {
		t.Error("a result in doubt is said to be known")
	}
	if got := w.Cell(Place{"Stock", 20, 1}); got.Text != "P17" {
		t.Errorf("A20 is %v", got)
	}
	// What waits for the rest ends once that is there.
	last := make(chan Cell)
	go func() { last <- w.Cell(Place{"Stock", 3002, 1}) }()
	select {
	case c := <-last:
		t.Fatalf("the last row is %v before it is read", c)
	case <-time.After(20 * time.Millisecond):
	}
	goOn()
	if c := <-last; c.Text != "P2999" {
		t.Errorf("the last row is %v", c)
	}
	if err := w.Wait(); err != nil || !w.Has(Area{"Stock", 1, 1, 9999, 9}) {
		t.Errorf("read: %v", err)
	}
	if u := w.Used("Stock"); u.Row2 != 3002 {
		t.Errorf("used: %v", u)
	}
}

// A fault late in a file is told by Wait, and by what returns an error.
func TestBeginFaults(t *testing.T) {
	for what, c := range map[string]struct{ end, says string }{
		"past the end":        {`<row r="1048577"><c r="A1048577"><v>1</v></c></row>`, "damaged"},
		"broken":              {`<row r="9000"><c r="A9000"><v>1</`, ""},
		"back":                {`<row r="2"><c r="C2"><v>1</v></c></row>`, "not in order"},
		"cut off after a row": {"</sheetData></worksheet>", "breaks off"},
	} {
		data := longBook(t, 3000, c.end)
		if what == "cut off after a row" {
			data = editPart(t, data, "xl/worksheets/sheet1.xml", func(s string) string { return s[:strings.Index(s, c.end)] })
		}
		goOn := held(t, 4)
		w, err := Begin("Long.xlsx", data)
		if err != nil {
			t.Fatalf("%s: %v", what, err)
		}
		if got := w.Cell(Place{"Stock", 3, 1}); got.Text != "P0" {
			t.Errorf("%s: A3 is %v", what, got)
		}
		goOn()
		err = w.Wait()
		if err == nil || !strings.HasPrefix(err.Error(), "Long.xlsx: ") || !strings.Contains(err.Error(), c.says) {
			t.Errorf("%s: %v", what, err)
		}
		if _, open := Open("Long.xlsx", data); (open == nil) != (what == "back" || what == "cut off after a row") {
			t.Errorf("%s: opened whole: %v", what, open)
		}
		if w.Has(Area{"Stock", 3, 1, 3, 1}) {
			t.Errorf("%s: it still has cells", what)
		}
		if _, err := w.Run(Cmd("set", "Stock!A1", "x")); err == nil {
			t.Errorf("%s: it was edited", what)
		}
		if _, err := w.View("Stock"); err == nil {
			t.Errorf("%s: it was drawn", what)
		}
	}
	if _, err := Begin("a.xlsx", []byte("no zip")); err == nil {
		t.Error("no workbook was begun")
	}
}

// A .csv file says its sheet at once, and its cells when they are read.
func TestBeginCSV(t *testing.T) {
	data := []byte("Code;Price\nA;1,5\nB;2\n")
	w, err := Begin("Net prices.csv", data)
	if err != nil {
		t.Fatal(err)
	}
	whole, err := Open("Net prices.csv", data)
	if err != nil {
		t.Fatal(err)
	}
	if fmt.Sprint(w.Sheets()) != fmt.Sprint(whole.Sheets()) {
		t.Errorf("%q, not %q", w.Sheets(), whole.Sheets())
	}
	s := w.Sheets()[0]
	if a := (Area{s, 1, 1, 9, 9}); cellsOf(w, a) != cellsOf(whole, a) || !w.Has(a) {
		t.Error("its cells are others")
	}
	if _, err := w.First(s); err != nil {
		t.Error(err)
	}
}

// A small sheet is there before the large one beside it is read, to its last row and
// past it; so is that a sheet does not exist, and that a line has no cells.
func TestBeginSmallSheet(t *testing.T) {
	// On one processor sheets are read one after the other, and the large one may go first.
	defer runtime.GOMAXPROCS(runtime.GOMAXPROCS(max(2, runtime.GOMAXPROCS(0))))
	data := longBook(t, 3000, "")
	data = editPart(t, data, "xl/workbook.xml", func(s string) string { return strings.Replace(s, ` fullCalcOnLoad="1"`, "", 1) })
	goOn := held(t, 6)
	w, err := Begin("Long.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	soon := func(what string, ask func() string, want string) {
		t.Helper()
		got := make(chan string, 1)
		go func() { got <- ask() }()
		select {
		case s := <-got:
			if s != want {
				t.Errorf("%s: %s, not %s", what, s, want)
			}
		case <-time.After(time.Minute):
			t.Errorf("%s: it waits", what)
			goOn()
		}
	}
	all := func(sheet string) Area { return Area{sheet, 1, 1, MaxRows, MaxCols} }
	count := func(a Area) string {
		n := 0
		for range w.Cells(a) {
			n++
		}
		return fmt.Sprint(n, w.Has(a))
	}
	soon("first", func() string { v, err := w.First("Other"); return fmt.Sprint(err, v.Read) }, "<nil> 0")
	soon("all its cells", func() string { return count(all("Other")) }, "1 true")
	soon("past its end", func() string { return fmt.Sprint(w.Cell(Place{"Other", 500, 2}).Shown() == "") }, "true")
	soon("no such sheet", func() string { return count(all("Nope")) }, "0 true")
	soon("a column", func() string { p, _ := At("Stock!B:B"); return fmt.Sprintf("%q", w.Cell(p).Shown()) }, `""`)
	if w.Has(all("Stock")) {
		t.Error("the large sheet is said to be read")
	}
	goOn()
	if err := w.Wait(); err != nil {
		t.Error(err)
	}
}

// Texts that cannot be read are never given as empty.
func TestBeginBrokenTexts(t *testing.T) {
	data := longBook(t, 3000, "")
	data = editPart(t, data, "xl/worksheets/sheet1.xml", func(s string) string {
		return strings.Replace(s, `<c r="A3" t="inlineStr"><is><t>P0</t></is></c>`, `<c r="A3" t="s"><v>900</v></c>`, 1)
	})
	data = editPart(t, data, "xl/sharedStrings.xml", func(s string) string { return s[:strings.Index(s, "</sst>")] + "<si><t>x</" })
	w, err := Begin("Long.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	if got := w.Cell(Place{"Stock", 3, 2}); got.Shown() != "" || w.Has(Area{"Stock", 3, 1, 3, 1}) {
		t.Errorf("given beside a text that is not known: %v", got)
	}
	if err := w.Wait(); err == nil || !strings.Contains(err.Error(), "shared strings") {
		t.Errorf("Wait: %v", err)
	}
}

// What was given early is not changed when a result comes to be doubted.
func TestBeginDoubt(t *testing.T) {
	data := longBook(t, 3000, "")
	w, err := Begin("Long.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	over := make(chan struct{})
	var wg sync.WaitGroup
	for range 3 {
		wg.Go(func() {
			for {
				w.Has(Area{"Stock", 2, 1, 2, 4})
				select {
				case <-over:
					return
				default:
				}
			}
		})
	}
	if err := w.Wait(); err != nil {
		t.Error(err)
	}
	close(over)
	wg.Wait()
}

// An empty file is one, however it is given.
func TestOpenNothing(t *testing.T) {
	for _, open := range []func(string, []byte) (*Workbook, error){Open, Begin} {
		if _, err := open("a.xlsx", nil); err == nil {
			t.Error("no bytes are a workbook")
		}
		w, err := open("a.csv", nil)
		if err != nil {
			t.Fatal(err)
		}
		if err := w.Wait(); err != nil || cellsOf(w, Area{w.Sheets()[0], 1, 1, 9, 9}) != "" {
			t.Errorf("an empty .csv file: %v", err)
		}
	}
}
