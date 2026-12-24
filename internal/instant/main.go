// Command instant measures what a program on the root package waits for: opening
// a workbook, its looks, the first screen of cells, an edit, a filter, an order, a
// save, and the memory held.
//
//	go run ./internal/instant              all files, 5 times each
//	go run ./internal/instant -n 9 large.xlsx
//	go run ./internal/instant -acts        every editing command (acts.go)
//
// It makes its files itself, in memory, and leaves none. Each time is a process of
// its own. The numbers are milliseconds by the clock and of processor time, the
// middle one of the times and, in brackets, the least and the most.
package main

import (
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"slices"
	"syscall"
	"time"

	"github.com/eemax/sheets"
)

type step struct {
	Name       string
	Clock, CPU float64 // milliseconds; of memory, Clock is megabytes
	Memory     bool
}

func main() {
	times := flag.Int("n", 5, "times each")
	one := flag.String("one", "", "")
	questions := flag.Bool("questions", false, "")
	acts := newActFlags()
	flag.Parse()
	if *acts.on {
		if err := actsMain(acts, *times); err != nil {
			fatal(err)
		}
		return
	}
	if *one != "" {
		if err := json.NewEncoder(os.Stdout).Encode(measure(*one, *questions)); err != nil {
			fatal(err)
		}
		return
	}
	dir, err := os.MkdirTemp("", "instant")
	if err != nil {
		fatal(err)
	}
	defer os.RemoveAll(dir)
	for _, f := range files {
		if flag.NArg() > 0 && !slices.Contains(flag.Args(), f.name) {
			continue
		}
		data := f.data()
		at := filepath.Join(dir, f.name)
		if err := os.WriteFile(at, data, 0o600); err != nil {
			fatal(err)
		}
		var runs [][]step
		for range *times {
			var steps []step
			for _, part := range []string{"-questions=false", "-questions"} {
				cmd := exec.Command(os.Args[0], "-one", at, part)
				cmd.Stderr = os.Stderr
				out, err := cmd.Output()
				var more []step
				if err = errors.Join(err, json.Unmarshal(out, &more)); err != nil {
					os.RemoveAll(dir)
					fatal(err)
				}
				steps = append(steps, more...)
			}
			runs = append(runs, steps)
		}
		fmt.Printf("%s, %s, %.1f MB\n", f.name, f.what, float64(len(data))/1e6)
		for i, s := range runs[0] {
			clock, cpu := spread(runs, i, func(s step) float64 { return s.Clock }), spread(runs, i, func(s step) float64 { return s.CPU })
			if s.Memory {
				fmt.Printf("  %-34s %26s MB\n", s.Name, clock)
			} else {
				fmt.Printf("  %-34s %26s ms   processor %s\n", s.Name, clock, cpu)
			}
		}
	}
}

func spread(runs [][]step, i int, of func(step) float64) string {
	var v []float64
	for _, r := range runs {
		v = append(v, of(r[i]))
	}
	slices.Sort(v)
	f := "%.1f [%.1f-%.1f]"
	if v[len(v)/2] >= 20 {
		f = "%.0f [%.0f-%.0f]"
	}
	return fmt.Sprintf(f, v[len(v)/2], v[0], v[len(v)-1])
}

func fatal(err error) {
	fmt.Fprintln(os.Stderr, "instant:", err)
	os.Exit(1)
}

func must[T any](v T, err error) T {
	if err != nil {
		fatal(err)
	}
	return v
}

func used() (cpu time.Duration, most float64) {
	var u syscall.Rusage
	_ = syscall.Getrusage(syscall.RUSAGE_SELF, &u)
	most = float64(u.Maxrss)
	if runtime.GOOS != "darwin" {
		most *= 1024
	}
	return time.Duration(u.Utime.Nano() + u.Stime.Nano()), most / 1e6
}

// measure is one process's: the edits, or what is asked of a workbook that is begun.
func measure(at string, questions bool) (steps []step) {
	data := must(os.ReadFile(at))
	name := filepath.Base(at)
	var f file
	for _, x := range files {
		if x.name == name {
			f = x
		}
	}
	do := func(name string, fn func()) {
		c, _ := used()
		t := time.Now()
		fn()
		d := time.Since(t)
		now, _ := used()
		steps = append(steps, step{Name: name, Clock: d.Seconds() * 1e3, CPU: (now - c).Seconds() * 1e3})
	}
	held := func(name string) {
		runtime.GC()
		runtime.GC()
		var m runtime.MemStats
		runtime.ReadMemStats(&m)
		steps = append(steps, step{Name: name, Clock: float64(m.HeapAlloc) / 1e6, Memory: true})
	}
	settle := func(w *sheets.Workbook) { w.Ready(); time.Sleep(100 * time.Millisecond) }

	runtime.GC()
	if questions {
		var b *sheets.Workbook
		do("begin: the sheets are known", func() { b = must(sheets.Begin(name, data)) })
		do("  and the first screen is there", func() {
			must(b.First(b.Sheets()[0]))
			screen(b, b.Sheets()[0])
		})
		do("  and all of it", func() {
			if err := b.Wait(); err != nil {
				fatal(err)
			}
		})
		sheet := b.Sheets()[len(b.Sheets())-1]
		first := sheets.Condition{Words: f.column + " " + f.cond}
		do("a filter asked, the first", func() { must(b.Filter(sheet, first)) })
		do("  the next of that column", func() { must(b.Filter(sheet, sheets.Condition{Words: f.column + " not blank"})) })
		do("the choices of another", func() { must(b.Choices(sheet, f.choices, first)) })
		do("  the next of that column", func() { must(b.Choices(sheet, f.choices)) })
		whole := sheets.Area{Sheet: sheet, Row1: 1, Col1: 1, Row2: f.rows, Col2: f.cols}
		do("an order asked, the first", func() { must(b.Order(whole.String(), f.sort)) })
		do("  the next by that column", func() { must(b.Order(whole.String(), f.sort+":desc")) })
		held("held after the questions")
		runtime.KeepAlive(b)
		return steps
	}
	var w *sheets.Workbook
	do("open", func() { w = must(sheets.Open(name, data)) })
	sheet := w.Sheets()[len(w.Sheets())-1]
	do("what the sheet looks like", func() { must(w.View(sheet)) })
	do("600 cells", func() { screen(w, sheet) })
	held("held, opened and drawn")
	var c *sheets.Change
	cell := sheet + "!G5"
	do("set, the first", func() { c = must(w.Run(sheets.Cmd("set", cell, "12"))) })
	settle(c.After)
	do("set, the next", func() { c = must(c.After.Run(sheets.Cmd("set", cell, "13"))) })
	settle(c.After)
	do("save after it", func() { must(c.After.Bytes()) })
	whole := sheets.Area{Sheet: sheet, Row1: 1, Col1: 1, Row2: f.rows, Col2: f.cols}
	if filepath.Ext(name) != ".csv" {
		do("filter through Run", func() { must(w.Run(sheets.Cmd("filter", sheet, f.column+" "+f.cond))) })
	}
	do("sort through Run", func() { must(w.Run(sheets.Cmd("sort", whole.String(), f.sort))) })
	held("held at the end")
	runtime.KeepAlive(w)
	runtime.KeepAlive(c)
	_, most := used()
	return append(steps, step{Name: "the most held (resident)", Clock: most, Memory: true})
}

func screen(w *sheets.Workbook, sheet string) {
	n := 0
	for _, c := range w.Cells(sheets.Area{Sheet: sheet, Row1: 1, Col1: 1, Row2: 50, Col2: 12}) {
		n += len(c.Shown())
	}
	if n == 0 {
		fatal(errors.New("nothing to see"))
	}
}
