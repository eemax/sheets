package sheets_test

import (
	"errors"
	"fmt"
	"math/rand"
	"os"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"testing"

	"github.com/eemax/sheets"
)

// partedBook has a table with cells beside it, rules over both, which part as rows of
// the table alone come and go, and results that do not hold (one too large to lay out)
// with formulas that read them by their address in a text.
func partedBook(t testing.TB) *sheets.Workbook {
	var s strings.Builder
	s.WriteString("item\tunits\tprice\t\tbeside\tmore\n")
	for i := range 14 {
		if i < 9 {
			fmt.Fprintf(&s, "i%d\t%d\t%d\t", i, (i*7)%10, 10+i)
		} else {
			s.WriteString("\t\t\t")
		}
		fmt.Fprintf(&s, "\t%d\t%d\n", (i*3)%8, 100+i)
	}
	w, err := sheets.New("Parted.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	c, err := w.Run(
		sheets.Command{Words: []string{"write", "D!A1"}, Input: s.String()},
		sheets.Cmd("table", "add", "D!A1:C10", "Fruit"),
		sheets.Cmd("cond", "D!A2:F14", "=$B2>4", "fill=lightyellow"),
		sheets.Cmd("cond", "D!B2:E12", "=B2>B$3", "bold"),
		sheets.Cmd("cond", "D!C3:F9", ">3", "italic"),
		sheets.Cmd("set", "E!A1", "1"),
		sheets.Cmd("set", "Big!A1", "=IF(E!A1>2,SEQUENCE(700,500),SEQUENCE(9,6))"),
		sheets.Cmd("set", "E!B1", `=INDIRECT("Big!C5")+1`),
		sheets.Cmd("set", "E!B2", `=SUM(INDIRECT("D!B2:B9"))`),
		sheets.Cmd("set", "E!B3", `=B1+Big!B2`),
	)
	if err != nil {
		t.Fatal(err)
	}
	return c.After
}

func partedEdit(r *rand.Rand) sheets.Command {
	n := func(from, to int) int { return from + r.Intn(to-from+1) }
	pick := func(some ...string) string { return some[r.Intn(len(some))] }
	block := func() string {
		c1, r1 := n(0, 4), n(2, 11)
		return fmt.Sprintf("%c%d:%c%d", 'A'+c1, r1, 'A'+n(c1, 5), n(r1, 13))
	}
	script := func(js string) sheets.Command {
		return sheets.Command{Words: []string{"script"}, Input: js}
	}
	switch r.Intn(13) {
	case 0, 1, 2:
		return script(fmt.Sprintf(`workbook.getTable("Fruit").deleteRowsAt(%d, %d)`, n(0, 5), n(1, 2)))
	case 3, 4:
		return script(fmt.Sprintf(`workbook.getTable("Fruit").addRow(-1, ["new", %d, %d])`, n(0, 9), n(1, 30)))
	case 5:
		return sheets.Cmd("copy", "D!"+block(), pick("D!", "D!", "E!")+fmt.Sprintf("%c%d", 'A'+n(4, 9), n(4, 14)))
	case 6:
		return sheets.Cmd("move", "D!"+block(), pick("D!", "D!", "E!")+fmt.Sprintf("%c%d", 'H'+n(0, 3), n(4, 14)))
	case 7:
		return sheets.Cmd("cond", "D!"+block(), "--clear")
	case 8:
		return sheets.Cmd("cond", "D!"+block(), pick("=$B2>4", "=$E3<$B3", ">5"), pick("bold", "fill=lightblue"))
	case 9:
		return sheets.Cmd("rows", pick("insert", "delete"), fmt.Sprintf("D!%d", n(2, 12)))
	case 10:
		return sheets.Cmd("set", "E!A1", strconv.Itoa(n(1, 4))) // too large from 3 on
	case 11:
		return sheets.Cmd("set", fmt.Sprintf("E!C%d", n(1, 3)), pick(`=INDIRECT("Big!D"&A1*2)`, `=SUM(INDIRECT("Big!A1:B9"))`, `=SUM(D!B2:B9)+B1`, `=INDIRECT("E!B1")`))
	}
	return sheets.Cmd("set", fmt.Sprintf("D!%c%d", 'B'+n(0, 4), n(2, 12)), strconv.Itoa(n(0, 9)))
}

// partedState is all a workbook says of its cells, with their results and why they have
// none, its rules and its record of them.
func partedState(w *sheets.Workbook) map[string]string {
	out := everyState(w, "Big")
	for _, s := range w.Sheets() {
		if s == "Big" {
			continue
		}
		u := w.Used(s)
		for _, p := range jeach(sheets.Area{Sheet: s, Row1: 1, Col1: 1, Row2: u.Row2, Col2: u.Col2}) {
			out[p.String()+" shows"] = fmt.Sprintf("%+v", w.Cell(p))
		}
		for _, list := range []string{"cond", "style"} {
			words := []string{list, s, "--list"}
			if list == "style" {
				words = []string{list, "--list"}
			}
			c, err := w.Run(sheets.Cmd(words...))
			if err != nil {
				panic(err)
			}
			out[s+" "+list] = c.Said[0].Text
		}
	}
	return out
}

// byHand runs commands one by one, each on the file the one before wrote.
func byHand(w *sheets.Workbook, some []sheets.Command) (*sheets.Workbook, error) {
	for _, x := range some {
		data, err := w.Bytes()
		if err != nil {
			return nil, err
		}
		if w, err = sheets.Open("Parted.xlsx", data); err != nil {
			return nil, err
		}
		c, err := w.Run(x)
		if err != nil {
			return nil, fmt.Errorf("%v: %w", x, err)
		}
		w = c.After
	}
	return w, nil
}

// TestParted: a workbook held, with changes taken out and put back, has the rules, the
// record of them and the results that the same commands give one by one on its file, and
// both editors give the same. Rules part in it, and results that do not hold are read.
func TestParted(t *testing.T) {
	seed := int64(0)
	if s := os.Getenv("SEED"); s != "" {
		seed, _ = strconv.ParseInt(s, 10, 64)
	}
	tries, size := 12, 5
	if testing.Short() || sheets.RaceSlow > 1 {
		tries, size = 4, 4
	}
	modes := []string{"always", "never"}
	ends := make([][2]string, tries)
	var out, stood, parted, unknown atomic.Int64
	for m, mode := range modes {
		t.Run(mode, func(t *testing.T) {
			t.Setenv("SHEETS_STREAM", mode)
			first := partedBook(t)
			var wg sync.WaitGroup
			next := make(chan int)
			for range 4 {
				wg.Go(func() {
					for i := range next {
						ends[i][m] = oneParted(t, first, rand.New(rand.NewSource(seed*1000+int64(i))), size, i%6 == 0, &out, &stood, &parted, &unknown)
					}
				})
			}
			for i := range tries {
				next <- i
			}
			close(next)
			wg.Wait()
		})
	}
	for i, e := range ends {
		if e[0] != e[1] {
			t.Errorf("SEED=%d, %d: the streaming editor\n%.3000s\nthe full one\n%.3000s", seed, i, e[0], e[1])
		}
	}
	t.Logf("%d changes taken out, %d stood; %d workbooks with rules on ranges apart, %d with results unknown", out.Load(), stood.Load(), parted.Load(), unknown.Load())
	if sheets.RaceSlow == 1 && !testing.Short() && (out.Load() < 60 || parted.Load() < 10 || unknown.Load() < 4) {
		t.Error("too few to tell")
	}
}

func oneParted(t *testing.T, first *sheets.Workbook, r *rand.Rand, size int, large bool, taken, stood, parted, unknown *atomic.Int64) string {
	h := sheets.NewHistory(first)
	for try := 0; try < 60 && len(h.Changes()) < size; try++ {
		edit := partedEdit(r)
		if large && try == 0 {
			edit = sheets.Cmd("set", "E!A1", "3")
		}
		c, err := h.Now().Run(edit)
		if err != nil || !c.Changed() {
			continue
		}
		if h, err = h.Then(c); err != nil {
			t.Error(err)
			return ""
		}
	}
	said := func(h *sheets.History) (some []sheets.Command, text string) {
		for _, c := range h.Changes() {
			if c != nil {
				some = append(some, c.Commands...)
			}
		}
		for _, x := range some {
			text += x.String() + " " + x.Input + "\n"
		}
		return some, text
	}
	check := func(what string, h *sheets.History) map[string]string {
		is := partedState(h.Now())
		some, text := said(h)
		w, err := byHand(first, some)
		if err != nil {
			t.Errorf("%s: by hand: %v\n%s", what, err, text)
			return is
		}
		if d := stateDiffers(partedState(w), is); d != "" {
			t.Errorf("%s: %s\n%s", what, d, text)
		}
		return is
	}
	whole := check("as made", h)
	if strings.Contains(whole["D style"], ",") {
		parted.Add(1)
	}
	if c := h.Now().Cell(sheets.Place{Sheet: "E", Row: 1, Col: 2}); c.Unknown {
		unknown.Add(1)
	}
	for i := range h.Changes() {
		a, err := h.Without(i)
		if err != nil {
			var at *sheets.Stands
			if !errors.As(err, &at) {
				t.Errorf("without %d: %v", i, err)
			}
			stood.Add(1)
			continue
		}
		taken.Add(1)
		check(fmt.Sprint("without ", i), a)
		back, err := a.With(i)
		if err != nil {
			t.Errorf("%d does not go in again: %v", i, err)
			continue
		}
		if d := stateDiffers(whole, partedState(back.Now())); d != "" {
			_, text := said(h)
			t.Errorf("%d out and in again: %s\n%s", i, d, text)
		}
	}
	_, text := said(h)
	for _, k := range jsorted(whole) {
		if strings.HasSuffix(k, " shows") || strings.HasSuffix(k, " cond") || strings.HasSuffix(k, " style") {
			text += k + ": " + whole[k] + "\n"
		}
	}
	return text
}
