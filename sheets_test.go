package sheets

import (
	"os"
	"runtime"
	"testing"
	"time"
)

func TestBig(t *testing.T) {
	data, err := os.ReadFile(os.Getenv("BIG"))
	if err != nil {
		t.Skip(err)
	}
	step := func(what string, fn func()) {
		at := time.Now()
		fn()
		t.Logf("%-28s %8.1f ms", what, float64(time.Since(at).Microseconds())/1000)
	}
	var w *Workbook
	step("open", func() { w, err = Open("Range cost 2027.xlsx", data) })
	if err != nil {
		t.Fatal(err)
	}
	step("ready", w.Ready)
	run := func(ws ...string) {
		var c *Change
		step(ws[0]+" "+ws[1], func() { c, err = w.Run(Cmd(ws...)) })
		if err != nil {
			t.Fatal(err)
		}
		t.Logf("  %s written=%v", c.Said[0].Text, c.After.state.Written())
		step("  cells", func() { c.Cells() })
		for i, x := range c.Cells() {
			if i < 6 {
				t.Logf("    %v (was %v) %v → %v written=%v", x.Place, x.Was, x.Before, x.After, x.Written)
			}
		}
		t.Log("  cells: ", len(c.Cells()), c.Way.Steps())
		w = c.After
	}
	t.Log(w.Sheets())
	run("set", "Products!K10", "12.5")
	run("set", "Products!K11", "13.5")
	run("set", "Products!K12", "=N12*2")
	step("bytes", func() { _, err = w.Bytes() })
	if err != nil {
		t.Fatal(err)
	}
	run("set", "Products!K13", "13.5")
	step("view", func() { _, err = w.View("Products") })
	step("seen 60x30", func() {
		v, _ := w.View("Products")
		for range v.Seen(Area{"Products", 1, 1, 60, 30}) {
		}
	})
	step("read by", func() { w.ReadBy(Place{"Products", 12, 11}) })
	run("style", "Products!K13", "bold")
	run("set", "Products!K14", "13.5")
	run("rows", "insert", "Products!20:21")
	run("sort", "Products!A5:AC3216", "K:desc")
	run("sort", "Products!A5:AC3216", "A")
	run("cols", "insert", "Products!D:D")
	run("set", "Products!L20", "4")
	run("set", "Products!K14", "13.5")
}

func BenchmarkType(b *testing.B) {
	data, err := os.ReadFile(os.Getenv("BIG"))
	if err != nil {
		b.Skip(err)
	}
	w, err := Open("Range cost 2027.xlsx", data)
	if err != nil {
		b.Fatal(err)
	}
	w.Ready()
	b.ResetTimer()
	b.ReportAllocs()
	for i := range b.N {
		c, err := w.Run(Cmd("set", "Products!K10", []string{"12.5", "13"}[i%2]))
		if err != nil {
			b.Fatal(err)
		}
		c.Cells()
	}
}

func BenchmarkEdit(b *testing.B) {
	data, err := os.ReadFile(os.Getenv("BIG"))
	if err != nil {
		b.Skip(err)
	}
	w, err := Open("Range cost 2027.xlsx", data)
	if err != nil {
		b.Fatal(err)
	}
	w.Ready()
	for _, c := range []Command{
		Cmd("sort", "Products!A5:AC3216", "K:desc"),
		Cmd("style", "Products!K13", "bold"),
		Cmd("rows", "insert", "Products!20:21"),
		Cmd("cols", "insert", "Products!D:D"),
		Cmd("move", "Products!K13", "Products!AE13"),
		Cmd("sheet", "add", "New"),
	} {
		b.Run(c.Words[0], func(b *testing.B) {
			b.ReportAllocs()
			for range b.N {
				if _, err := w.Run(c); err != nil {
					b.Fatal(err)
				}
			}
		})
	}
}

func TestHistoryMemory(t *testing.T) {
	data, err := os.ReadFile(os.Getenv("BIG"))
	if err != nil {
		t.Skip(err)
	}
	w, err := Open("Range cost 2027.xlsx", data)
	if err != nil {
		t.Fatal(err)
	}
	w.Ready()
	heap := func() float64 {
		runtime.GC()
		runtime.GC()
		var m runtime.MemStats
		runtime.ReadMemStats(&m)
		return float64(m.HeapAlloc) / 1e6
	}
	t.Logf("open: %.0f MB", heap())
	kept := []*Workbook{w}
	do := func(what string, n int, cmd func(i int) Command, bytes bool) {
		at := time.Now()
		for i := range n {
			c, err := w.Run(cmd(i))
			if err != nil {
				t.Fatal(err)
			}
			w = c.After
			w.Cell(Place{"Products", 5, 5})
			if bytes {
				w.Bytes()
			}
			kept = append(kept, w)
		}
		t.Logf("%d %s: %.0f MB, %.0f ms each", n, what, heap(), float64(time.Since(at).Milliseconds())/float64(n))
	}
	typed := func(i int) Command { return Cmd("set", Place{"Products", 5 + i, 11}.String(), "2.5") }
	do("typed", 300, typed, false)
	do("typed and saved", 100, typed, true)
	do("styled", 10, func(i int) Command { return Cmd("style", Place{"Products", 5 + i, 3}.String(), "bold") }, true)
	at := time.Now()
	kept[150].Bytes()
	t.Logf("bytes of the 150th: %v", time.Since(at))
	runtime.KeepAlive(kept)
}
