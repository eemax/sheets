package sheets_test

import (
	"archive/zip"
	"bytes"
	"cmp"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"maps"
	"math/rand"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"regexp"
	"runtime"
	"runtime/debug"
	"slices"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"time"

	"github.com/eemax/sheets"
	"github.com/eemax/sheets/internal/cli"
	"github.com/eemax/sheets/internal/fuzz"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/eemax/sheets/internal/xlsxtest"
)

// What a held workbook says before its file is written is what the file says once it
// is, and what the same commands come to when each is run on a file opened anew.
//
// TestSameness makes random runs: a workbook (sameness_books_test.go), a chain of
// changes a hand could make (sameness_acts_test.go), now and then from an earlier
// version on, and the file asked for after every change, after one, after some, only at
// the end, or by two at once while a third goes on. For every version it compares:
//
//	memory   what is asked of it before its file is, with what its file says opened anew
//	answer   what the change said, moved and restyled, or why it was refused, with the
//	         same commands on the version before, opened from its file
//	bytes    its file with the one those commands leave, part by part, to the byte
//	still    what it said early with what it says at the end
//	disk     in some runs: with the command line itself, on a file on disk
//	editors  in some runs: the streaming editor with the full one
//
// It knows nothing of how a version is made, and shares no code with what makes it.
//
//	SEED=7 ROUNDS=1 go test -run 'TestSameness$' .      one run again, as a failure names it
//	GOMAXPROCS=4 SEED=1000 ROUNDS=5000 go test -run 'TestSameness$' -timeout 0 -v .
//	BOOK=orchard.xlsx (or BOOK=made)                    from this workbook alone
//	FAILS=50                                            go on after that many failures (5)
//	STARTS=n                                            every nth run starts the command line (12)
//
// A failure is shrunk to the fewest commands that still fail, and leaves its workbook and
// its commands as a script in a folder it names.
func TestSameness(t *testing.T) {
	forceWhole(t)
	defer debug.SetGCPercent(debug.SetGCPercent(400)) // many small workbooks: a third less time
	rounds, first := 80, int64(1)
	if sheets.RaceSlow > 1 {
		rounds = 8
	}
	if testing.Short() {
		rounds /= 4
	}
	rounds = int(envNumber(t, "ROUNDS", int64(rounds)))
	first = envNumber(t, "SEED", first)
	most := envNumber(t, "FAILS", 5)
	starts := envNumber(t, "STARTS", 12)
	only := os.Getenv("BOOK")

	var n samenessCounts
	var failed, next atomic.Int64
	known, slowest := map[string]int{}, time.Duration(0)
	var slow int64
	var mu sync.Mutex
	var wg sync.WaitGroup
	for range runtime.GOMAXPROCS(0) {
		wg.Go(func() {
			for failed.Load() < most {
				i := next.Add(1) - 1
				if i >= int64(rounds) {
					return
				}
				began := time.Now()
				p := aRun(t, first+i, only, starts)
				d := p.judge(&n)
				n.runs.Add(1)
				why := ""
				if d != nil {
					why = knownFault(d)
				}
				mu.Lock()
				if took := time.Since(began); took > slowest {
					slowest, slow = took, p.seed
				}
				if why != "" {
					known[why]++
				}
				mu.Unlock()
				if d == nil || why != "" {
					continue
				}
				if failed.Add(1) <= most {
					small, d := p.shrink(d)
					t.Error(small.report(d))
				}
			}
		})
	}
	wg.Wait()
	t.Logf("%d runs, %d changes made and %d refused; %d versions compared, %d changes were made on a version whose file was not written; %d runs on disk with both editors; the slowest took %v (SEED=%d)",
		n.runs.Load(), n.changes.Load(), n.refused.Load(), n.versions.Load(), n.unwritten.Load(), n.disk.Load(), slowest.Round(time.Millisecond), slow)
	for _, why := range slices.Sorted(maps.Keys(known)) {
		t.Logf("known: %d runs ended at: %s", known[why], why)
	}
	if rounds >= 80 && only == "" && failed.Load() == 0 && (n.changes.Load() < int64(rounds)*3 || n.unwritten.Load() < int64(rounds) || n.refused.Load()*2 > n.changes.Load()) {
		t.Error("too few changes to tell")
	}
}

// forceWhole has every change of a held workbook made on its file with WHOLE=1: a run
// that fails without it and passes with it is the fault of what is done without the file.
func forceWhole(t testing.TB) {
	if os.Getenv("WHOLE") == "1" {
		cli.Whole = true
		t.Cleanup(func() { cli.Whole = false })
	}
}

type samenessCounts struct{ runs, changes, refused, versions, unwritten, disk atomic.Int64 }

func envNumber(t testing.TB, name string, or int64) int64 {
	s := os.Getenv(name)
	if s == "" {
		return or
	}
	n, err := strconv.ParseInt(s, 10, 64)
	if err != nil {
		t.Fatalf("%s=%s: %v", name, s, err)
	}
	return n
}

// A samenessRun is a workbook and what is done to it.
type samenessRun struct {
	seed  int64
	start startBook
	steps []samenessStep
	disk  bool  // with the command line, and with both editors, too
	want  []was // what it comes to by the book, once that is worked out
}

// A samenessStep is one Run of commands, and what is asked beside it.
type samenessStep struct {
	cmds []sheets.Command
	from int  // the version it is made on: 0 the start, n the one the nth step left
	look bool // the version it leaves is asked in memory at once
	save bool // its file is asked for at once, before anything goes on from it
	both bool // the file of the version it is made on is asked for by two while it runs
}

// A was is what a run came to by the book: each step on a file opened anew.
type was struct {
	data []byte
	c    *sheets.Change
	err  error
	bad  *samenessDiff // what is wrong with that already
}

// aRun makes up a run. Where it goes on from is what the steps before it left when each is
// run on a file opened anew: nothing is asked of a held workbook here.
func aRun(t testing.TB, seed int64, only string, starts int64) *samenessRun {
	r := rand.New(rand.NewSource(seed))
	p := &samenessRun{seed: seed, start: aStart(t, r, only), disk: starts > 0 && seed%starts == 0}
	n := 1 + r.Intn(12)
	saves := oneRand(r, 0, 100, 0, 12, 50, 30)
	looks := oneRand(r, 0, 0, 100, 40)
	p.want = []was{{data: p.start.data}}
	for range n {
		s := samenessStep{from: len(p.want) - 1, look: r.Intn(100) < looks, save: r.Intn(100) < saves, both: r.Intn(12) == 0}
		if r.Intn(9) == 0 {
			s.from = r.Intn(len(p.want))
		}
		w, err := sheets.Open(p.start.name, p.want[s.from].data)
		if err != nil {
			t.Errorf("SEED=%d: %s does not open: %v", seed, p.start.from, err)
			break
		}
		s.cmds = handOn(r, w).acts()
		p.steps = append(p.steps, s)
		p.want = append(p.want, p.byBook(len(p.steps)))
		if p.want[len(p.steps)].bad != nil {
			break
		}
	}
	return p
}

// byBook runs the nth step, from 1, on a file opened anew, and writes the one it leaves.
func (p *samenessRun) byBook(n int) was {
	s := p.steps[n-1]
	now := was{data: p.want[s.from].data}
	bad := func(kind, format string, args ...any) was {
		now.bad = &samenessDiff{kind: kind, step: n, what: fmt.Sprintf(format, args...), cmds: s.cmds}
		return now
	}
	w, err := sheets.Open(p.start.name, bytes.Clone(now.data))
	if err != nil {
		return bad("file", "what step %d left does not open: %v", s.from, err)
	}
	now.c, now.err = guarded(w, s.cmds)
	if e := new(panicked); errors.As(now.err, &e) {
		return bad("panic", "on a file opened anew: %v", now.err)
	}
	if now.err != nil || !now.c.Changed() {
		return now
	}
	if now.data, err = now.c.After.Bytes(); err != nil {
		return bad("file", "a file opened anew and changed is not written: %v", err)
	}
	if err := okForExcel(now.data); err != nil && okForExcel(p.start.data) == nil {
		return bad("file", "Excel would refuse it: %v", err)
	}
	return now
}

func oneRand(r *rand.Rand, some ...int) int { return some[r.Intn(len(some))] }

type panicked struct {
	what  any
	stack []byte
}

func (p *panicked) Error() string { return fmt.Sprintf("panic: %v\n%s", p.what, p.stack) }

func guarded(w *sheets.Workbook, cmds []sheets.Command) (c *sheets.Change, err error) {
	defer func() {
		if p := recover(); p != nil {
			c, err = nil, &panicked{p, debug.Stack()}
		}
	}()
	return w.Run(cmds...)
}

// A samenessDiff is the first difference of a run.
type samenessDiff struct {
	kind    string
	step    int // counted from 1; 0 for the start
	what    string
	cmds    []sheets.Command
	refused bool // the start is the test workbook Excel would not open
}

// judge makes a run and gives the first thing that is not the same.
func (p *samenessRun) judge(n *samenessCounts) (d *samenessDiff) {
	defer func() {
		if d != nil {
			d.refused = p.start.name == "refused.xlsx"
		}
	}()
	at := 0
	diff := func(kind, format string, args ...any) *samenessDiff {
		d := &samenessDiff{kind: kind, step: at, what: fmt.Sprintf(format, args...)}
		if at > 0 && at <= len(p.steps) {
			d.cmds = p.steps[at-1].cmds
		}
		return d
	}
	defer func() {
		if x := recover(); x != nil {
			d = diff("panic", "panic: %v\n%s", x, debug.Stack())
		}
	}()

	// By the book.
	if p.want == nil {
		p.want = []was{{data: p.start.data}}
		for at = 1; at <= len(p.steps); at++ {
			p.want = append(p.want, p.byBook(at))
			if p.want[at].bad != nil {
				break
			}
		}
	}
	want := p.want
	for _, x := range want[1:] {
		if x.bad != nil {
			return x.bad
		}
		if x.err != nil || !x.c.Changed() {
			n.refused.Add(1)
		} else {
			n.changes.Add(1)
		}
	}

	// Held.
	type version struct {
		w     *sheets.Workbook
		c     *sheets.Change
		of    int // the step that made it: a refused one leaves the version it was tried on
		early *samenessLook
		saved bool
	}
	at = 0
	w, err := sheets.Open(p.start.name, bytes.Clone(p.start.data))
	if err != nil {
		return diff("file", "the start does not open: %v", err)
	}
	held := []*version{{w: w, saved: true}}
	for i, s := range p.steps {
		at = i + 1
		on := held[s.from]
		if !on.saved {
			n.unwritten.Add(1)
		}
		var files [2][]byte
		var errs [2]error
		var wg sync.WaitGroup
		if s.both {
			for k := range files {
				wg.Go(func() { files[k], errs[k] = on.w.Bytes() })
			}
			on.saved = true
		}
		c, err := guarded(on.w, s.cmds)
		wg.Wait()
		if s.both {
			for k := range files {
				if errs[k] != nil {
					return diff("bytes", "while a change was made on it, the file of the version before was not written: %v", errs[k])
				}
				if d := partsApart(files[k], want[s.from].data); d != "" {
					return diff("bytes", "while a change was made on it, the version before gave another file: %s", d)
				}
			}
		}
		if e := new(panicked); errors.As(err, &e) {
			return diff("panic", "held: %v", err)
		}
		if d := answersApart(c, err, want[i+1].c, want[i+1].err); d != "" {
			return diff("answer", "%s", d)
		}
		if err != nil || !c.Changed() {
			held = append(held, on)
			continue
		}
		v := &version{w: c.After, c: c, of: at}
		held = append(held, v)
		if s.look {
			v.early = lookOver(v.w)
			if d := movesApart(c, want[i+1].c); d != "" {
				return diff("answer", "%s", d)
			}
		}
		if s.save {
			b, err := v.w.Bytes()
			if err != nil {
				return diff("bytes", "its file is not written: %v", err)
			}
			v.saved = true
			if d := partsApart(b, want[i+1].data); d != "" {
				return diff("bytes", "%s", d)
			}
		}
	}

	// Each version at the end, in any order: what is asked first may not tell on the others.
	order := rand.New(rand.NewSource(p.seed)).Perm(len(held))
	done := map[*version]bool{}
	for _, i := range order {
		v := held[i]
		if done[v] {
			continue
		}
		done[v] = true
		at = v.of
		n.versions.Add(1)
		now := lookOver(v.w)
		if v.early != nil {
			if d := v.early.apart(now, "first", "at the end"); d != "" {
				return diff("still", "%s", d)
			}
		}
		if v.c != nil {
			if d := movesApart(v.c, want[at].c); d != "" {
				return diff("answer", "%s", d)
			}
		}
		b, err := v.w.Bytes()
		if err != nil {
			return diff("bytes", "its file is not written: %v", err)
		}
		again, err := sheets.Open(p.start.name, bytes.Clone(b))
		if err != nil {
			return diff("file", "its file does not open: %v", err)
		}
		if d := now.apart(lookOver(again), "held", "in its file"); d != "" {
			return diff("memory", "%s", d)
		}
		if d := partsApart(b, want[at].data); d != "" {
			return diff("bytes", "%s", d)
		}
		if v.c != nil && (p.seed+int64(at))%4 == 0 {
			if x, y := v.c.Report(), want[at].c.Report(); x != y {
				return diff("answer", "the report is\n%s\nby the book\n%s", x, y)
			}
		}
	}
	if p.disk {
		n.disk.Add(1)
		return p.onDisk(want)
	}
	return nil
}

// okForExcel tells what Excel would stumble on, though sheets reads it.
func okForExcel(data []byte) error {
	return cmp.Or(xlsxtest.CheckOrder(data), xlsxtest.CheckTypes(data))
}

// answersApart compares what two runs of the same commands said, or why they were refused.
func answersApart(a *sheets.Change, errA error, b *sheets.Change, errB error) string {
	if fmt.Sprint(errA) != fmt.Sprint(errB) {
		return fmt.Sprintf("held, the error is %v\nby the book %v", errA, errB)
	}
	if errA != nil {
		x, y := new(sheets.Err), new(sheets.Err)
		if errors.As(errA, &x) != errors.As(errB, &y) || x.Index != y.Index {
			return fmt.Sprintf("held, command %d is refused, by the book %d: %v", x.Index, y.Index, errA)
		}
		return ""
	}
	if a.Changed() != b.Changed() {
		return fmt.Sprintf("held, it changed the workbook: %v; by the book: %v", a.Changed(), b.Changed())
	}
	// A fault of today: what is wrong with a file Excel refuses is not said again (Change.Note) by
	// a change whose file is not written: refused.xlsx, set Data!B3 5, then set Data!A10 TRUE.
	still := a.Note == "" && strings.HasPrefix(b.Note, "Excel would not open this file before this change, and still will not")
	if a.Note != b.Note && !still {
		return fmt.Sprintf("held, the note is %q, by the book %q", a.Note, b.Note)
	}
	for i := range a.Said {
		x, y := a.Said[i], b.Said[i]
		if a.Commands[i].Words[0] == "info" {
			// The size of a held workbook is said where its file is written, and only there.
			x.Text, y.Text = sizeSaid.ReplaceAllString(x.Text, "SIZE"), sizeSaid.ReplaceAllString(y.Text, "SIZE")
		}
		if x.Text != y.Text {
			return fmt.Sprintf("held, %s says\n%s\nby the book\n%s", a.Commands[i], x.Text, y.Text)
		}
		if !reflect.DeepEqual(x, y) {
			return fmt.Sprintf("held, %s offers %+v %v\nby the book %+v %v", a.Commands[i], x.Fixes, x.Problems, y.Fixes, y.Problems)
		}
	}
	return ""
}

// movesApart compares what two changes say they did to the cells.
func movesApart(a, b *sheets.Change) string {
	x, y := a.Cells(), b.Cells()
	if !slices.Equal(x, y) && slices.Equal(without(x, y), without(y, x)) {
		return fmt.Sprintf("%s: there are, held, %d, by the book %d", unknownLeftOut, len(x), len(y))
	}
	for i := range max(len(x), len(y)) {
		var p, q any = "nothing more", "nothing more"
		if i < len(x) {
			p = x[i]
		}
		if i < len(y) {
			q = y[i]
		}
		if p != q {
			return fmt.Sprintf("held, of %d changed cells number %d is\n%+v\nby the book, of %d\n%+v", len(x), i, p, len(y), q)
		}
	}
	if p, q := a.Restyled(), b.Restyled(); !slices.Equal(p, q) {
		return fmt.Sprintf("held, restyled are %v\nby the book %v", p, q)
	}
	p, errP := json.Marshal(a.Way)
	q, errQ := json.Marshal(b.Way)
	if errP != nil || errQ != nil || string(p) != string(q) {
		return fmt.Sprintf("held, the way is\n%s %v\nby the book\n%s %v", p, errP, q, errQ)
	}
	return ""
}

const unknownLeftOut = "cells whose result is not known now are left out"

// without takes from the cells of a change those that are not among some, where they are
// formulas whose result is no longer known.
func without(all, some []sheets.CellChange) []sheets.CellChange {
	return slices.DeleteFunc(slices.Clone(all), func(c sheets.CellChange) bool {
		return !c.Written && c.After.Unknown && !slices.Contains(some, c)
	})
}

// A samenessLook is all a program can ask of a version.
type samenessLook struct {
	sheets []string
	of     []sheetLook
}

type sheetLook struct {
	used  sheets.Area
	cells []cellLook
	view  []string // View's fields, each with its name
	seen  []seenLook
}

type cellLook struct {
	at    sheets.Place
	cell  sheets.Cell
	shown string
}

type seenLook struct {
	at    sheets.Place
	own   sheets.Look
	seen  sheets.Look
	paint string // what rules give beside the look
}

func lookOver(w *sheets.Workbook) *samenessLook {
	out := &samenessLook{sheets: w.Sheets()}
	for _, name := range out.sheets {
		s := sheetLook{used: w.Used(name)}
		for p, c := range w.Cells(s.used) {
			s.cells = append(s.cells, cellLook{p, c, c.Shown()})
		}
		v, err := w.View(name)
		if err != nil {
			s.view = []string{err.Error()}
			out.of = append(out.of, s)
			continue
		}
		x := reflect.ValueOf(v).Elem()
		for i := range x.NumField() {
			if f := x.Type().Field(i); f.IsExported() {
				s.view = append(s.view, fmt.Sprintf("%s %+v", f.Name, x.Field(i).Interface()))
			}
		}
		reach := v.Reach()
		s.view = append(s.view, fmt.Sprintf("Reach %v", reach))
		// Of a look that goes on to the sheet's end, as far as anything else is, and the last of it.
		for _, a := range []sheets.Area{
			{Sheet: name, Row1: 1, Col1: 1, Row2: min(reach.Row2+2, 450), Col2: min(reach.Col2+2, 24)},
			{Sheet: name, Row1: reach.Row2, Col1: max(1, reach.Col2-1), Row2: reach.Row2 + 1, Col2: reach.Col2 + 1}} {
			for p, c := range v.Seen(a) {
				paint := ""
				if len(c.By)+len(c.Unknown) > 0 || c.Bar != nil || c.Icon != nil || c.Why != "" {
					paint = fmt.Sprintf("%v %v %s", c.By, c.Unknown, c.Why)
					if c.Bar != nil {
						paint += fmt.Sprintf(" bar %+v", *c.Bar)
					}
					if c.Icon != nil {
						paint += fmt.Sprintf(" icon %+v", *c.Icon)
					}
				}
				s.seen = append(s.seen, seenLook{p, c.Own, c.Look, paint})
			}
		}
		out.of = append(out.of, s)
	}
	return out
}

func (a *samenessLook) apart(b *samenessLook, isA, isB string) string {
	if !slices.Equal(a.sheets, b.sheets) {
		return fmt.Sprintf("the sheets are, %s, %q; %s, %q", isA, a.sheets, isB, b.sheets)
	}
	for i, x := range a.of {
		y, name := b.of[i], a.sheets[i]
		if x.used != y.used {
			return fmt.Sprintf("%s is used, %s, over %v; %s, %v", name, isA, x.used, isB, y.used)
		}
		if d := firstOther(x.cells, y.cells); d >= 0 {
			return fmt.Sprintf("%s, cell %d is, %s,\n%s\n%s,\n%s", name, d, isA, nth(x.cells, d), isB, nth(y.cells, d))
		}
		if d := firstOther(x.view, y.view); d >= 0 {
			return fmt.Sprintf("%s has, %s,\n%s\n%s,\n%s", name, isA, nth(x.view, d), isB, nth(y.view, d))
		}
		if d := firstOther(x.seen, y.seen); d >= 0 {
			return fmt.Sprintf("%s looks, %s, like\n%s\n%s, like\n%s", name, isA, nth(x.seen, d), isB, nth(y.seen, d))
		}
	}
	return ""
}

func firstOther[T comparable](a, b []T) int {
	for i := range max(len(a), len(b)) {
		if i >= len(a) || i >= len(b) || a[i] != b[i] {
			return i
		}
	}
	return -1
}

func nth[T any](a []T, i int) string {
	if i >= len(a) {
		return "nothing more"
	}
	return fmt.Sprintf("%+v", a[i])
}

// partsApart compares two files part by part, and gives the first place that differs.
func partsApart(held, book []byte) string {
	if bytes.Equal(held, book) {
		return ""
	}
	a, errA := partsOf(held)
	b, errB := partsOf(book)
	if errA != nil || errB != nil {
		return fmt.Sprintf("the file does not open: held %v, by the book %v", errA, errB)
	}
	x, y := slices.Sorted(maps.Keys(a)), slices.Sorted(maps.Keys(b))
	if !slices.Equal(x, y) {
		return fmt.Sprintf("the file's parts are, held, %v\nby the book %v", x, y)
	}
	if slices.ContainsFunc(x, func(name string) bool {
		return (name == strs || strings.HasPrefix(name, "xl/worksheets/")) && a[name] != b[name]
	}) {
		// Two things go by the order of a map today, and make no difference: the full editor's
		// list of texts, and which of two new formats that are alike a cell gets. Then a cell is
		// compared by its text and the first format like its own, and the print of the file,
		// which is of the parts as they stand, not at all.
		spellOut(a)
		spellOut(b)
	}
	for _, name := range x {
		p, q := harmless(a[name]), harmless(b[name])
		if p == q {
			continue
		}
		at := 0
		for at < min(len(p), len(q)) && p[at] == q[at] {
			at++
		}
		piece := func(s string) string { return s[max(0, at-120):min(len(s), at+200)] }
		return fmt.Sprintf("%s differs at byte %d (held %d, by the book %d):\n%s\nby the book\n%s", name, at, len(p), len(q), piece(p), piece(q))
	}
	return ""
}

// harmless leaves out of a part what differs from one saving to the next, whoever saves:
// the time in docProps/core.xml.
func harmless(s string) string { return savedAt.ReplaceAllString(s, "TIME") }

var savedAt = regexp.MustCompile(`\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ`)

var sizeSaid = regexp.MustCompile(`· (?:[\d.,]+ (?:B|KB|MB)|not written yet) ·|\s*"bytes": ?\d+,?`)

var (
	textItem  = regexp.MustCompile(`(?s)<si(?:/>|>.*?</si>)`)
	textCell  = regexp.MustCompile(`( t="s"[^>]*>)<v>(\d+)</v>`)
	cellXfs   = regexp.MustCompile(`(?s)<cellXfs.*?</cellXfs>`)
	oneXf     = regexp.MustCompile(`(?s)<xf(?: [^>]*)?/>|<xf(?: [^>]*[^/])?>.*?</xf>`)
	styleOf   = regexp.MustCompile(`(<(?:c|row|col) (?:[^>]* )?(?:s|style)=")(\d+)"`)
	filePrint = regexp.MustCompile(`v3 [0-9a-f]{64}`)
)

const strs = "xl/sharedStrings.xml"

// spellOut puts texts in place of their numbers, and the list of them in order; and of
// formats that are alike the first.
func spellOut(parts map[string]string) {
	xfs := oneXf.FindAllString(cellXfs.FindString(parts["xl/styles.xml"]), -1)
	texts := textItem.FindAllString(parts[strs], -1)
	for name, s := range parts {
		switch {
		case strings.HasPrefix(name, "xl/worksheets/"):
			s = styleOf.ReplaceAllStringFunc(s, func(c string) string {
				m := styleOf.FindStringSubmatch(c)
				if n, _ := strconv.Atoi(m[2]); n < len(xfs) {
					return m[1] + strconv.Itoa(slices.Index(xfs, xfs[n])) + `"`
				}
				return c
			})
			parts[name] = textCell.ReplaceAllStringFunc(s, func(c string) string {
				m := textCell.FindStringSubmatch(c)
				if n, _ := strconv.Atoi(m[2]); n < len(texts) {
					return m[1] + texts[n]
				}
				return c
			})
		case name == "docProps/custom.xml":
			parts[name] = filePrint.ReplaceAllString(s, "PRINT")
		}
	}
	slices.Sort(texts)
	parts[strs] = textItem.ReplaceAllString(parts[strs], "") + strings.Join(texts, "")
}

func partsOf(data []byte) (map[string]string, error) {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, err
	}
	out := map[string]string{}
	for _, f := range zr.File {
		r, err := f.Open()
		if err != nil {
			return nil, err
		}
		b, err := io.ReadAll(r)
		r.Close()
		if err != nil {
			return nil, fmt.Errorf("%s: %w", f.Name, err)
		}
		if _, twice := out[f.Name]; twice {
			return nil, fmt.Errorf("%s is in it twice", f.Name)
		}
		out[f.Name] = string(b)
	}
	return out, nil
}

// onDisk repeats the run with both editors. Compare the package byte
// for byte with the same editor on disk. The other must leave the same
// workbook (as internal/fuzz compares them), but can store a string
// inline where the first uses shared strings.
func (p *samenessRun) onDisk(want []was) *samenessDiff {
	dir, err := os.MkdirTemp("", "sameness-disk-")
	if err != nil {
		panic(err)
	}
	defer os.RemoveAll(dir)
	file := filepath.Join(dir, p.start.name)
	stream, full := [][]byte{p.start.data}, [][]byte{p.start.data}
	respelled := make([]bool, len(p.steps)+1)
	for i, s := range p.steps {
		diff := func(kind, format string, args ...any) *samenessDiff {
			return &samenessDiff{kind: kind, step: i + 1, what: fmt.Sprintf(format, args...), cmds: s.cmds}
		}
		x, saidX, refusedX := commandLine(file, "always", stream[s.from], s.cmds)
		y, saidY, refusedY := commandLine(file, "never", full[s.from], s.cmds)
		stream, full = append(stream, x), append(full, y)
		actual, said, refused := x, saidX, refusedX
		if xlsx.StreamFrom() < 0 {
			actual, said, refused = y, saidY, refusedY
		}
		by := want[i+1]
		// Refused for the same reason: beside it the command line says where, and what to do.
		if by.err != nil && !strings.Contains(refused, by.err.Error()) || by.err == nil && refused != "" {
			return diff("disk", "the command line refuses with %q\nthe package with %v", refused, by.err)
		}
		if by.err == nil && len(s.cmds) == 1 && !s.cmds[0].JSON && !strings.HasPrefix(said, by.c.Said[0].Text) {
			return diff("disk", "the command line says\n%s\nthe package\n%s", said, by.c.Said[0].Text)
		}
		if d := partsApart(by.data, actual); d != "" {
			// A disk batch can save once where the package keeps each
			// version. A second save respells relationship paths and
			// attributes of hidden names. Compare every part in one
			// spelling there and on versions inheriting that difference.
			if len(s.cmds) == 1 && !respelled[s.from] {
				return diff("disk", "the package and the command line (\"by the book\") leave other files: %s", d)
			}
			if err := xlsxtest.SameSpelledOut(by.data, actual); err != nil {
				return diff("disk", "the package and the command line leave other files: %v", err)
			}
			respelled[i+1] = true
		}
		if refusedX != refusedY {
			return diff("editors", "the streaming editor's refusal is %q\nthe full editor's %q", refusedX, refusedY)
		}
		if d := fuzz.CompareEditors(x, y); d != "" {
			return diff("editors", "%s", d)
		}
	}
	return nil
}

// commandLine runs commands on a file on disk, in a process of its own: this one, as main.
func commandLine(file, stream string, data []byte, cmds []sheets.Command) (after []byte, said, refused string) {
	if err := os.WriteFile(file, data, 0o644); err != nil {
		panic(err)
	}
	var args []string
	input := cmds[0].Input
	if len(cmds) == 1 {
		n := 1 // the command's own words, before the file
		if slices.Contains([]string{"rows", "cols", "sheet", "table", "chart"}, cmds[0].Words[0]) {
			n = 2
		}
		args = slices.Concat(cmds[0].Words[:n], []string{file}, cmds[0].Words[n:])
		if cmds[0].JSON {
			args = append(args, "--json")
		}
	} else {
		args, input = []string{"do", file}, ""
		for _, c := range cmds {
			input += c.String() + "\n"
		}
	}
	ctx, stop := context.WithTimeout(context.Background(), 2*time.Minute)
	defer stop()
	cmd := exec.CommandContext(ctx, os.Args[0], args...)
	cmd.Env = append(os.Environ(), "SHEETS_TEST_MAIN=1", "SHEETS_UNDO=", "SHEETS_CACHE_DIR="+filepath.Join(filepath.Dir(file), "cache"), "SHEETS_CACHE=off", "SHEETS_STREAM="+stream, "GORACE=atexit_sleep_ms=0")
	cmd.Stdin = strings.NewReader(input)
	var out, bad bytes.Buffer
	cmd.Stdout, cmd.Stderr = &out, &bad
	if cmds[0].JSON && len(cmds) == 1 { // a refusal as JSON says the same
		defer func() {
			var said struct{ Error string }
			if json.Unmarshal([]byte(refused), &said) == nil {
				refused = said.Error
			}
		}()
	}
	clean := func(b []byte) string {
		return strings.ReplaceAll(string(b), filepath.Dir(file)+string(filepath.Separator), "")
	}
	if err := cmd.Run(); err != nil && bad.Len() > 0 { // without a word: a check that found something
		refused = clean(bad.Bytes())
	}
	after, err := os.ReadFile(file)
	if err != nil {
		panic(err)
	}
	return after, clean(out.Bytes()), refused
}

// shrink drops steps, commands and questions from a run for as long as it fails the same way.
func (p *samenessRun) shrink(d *samenessDiff) (*samenessRun, *samenessDiff) {
	end := time.Now().Add(time.Minute * time.Duration(min(sheets.RaceSlow, 5)))
	fails := func(q *samenessRun) bool {
		if time.Now().After(end) {
			return false
		}
		q.want = nil
		if got := q.judge(new(samenessCounts)); got != nil && got.kind == d.kind && knownFault(got) == "" {
			p, d = q, got
			return true
		}
		return false
	}
	// What goes by who comes first does not fail each time: then each run is tried more often.
	const goes = 12
	always := 0
	for range goes {
		if again := *p; fails(&again) {
			always++
		}
	}
	try := func(q *samenessRun) bool {
		if always == goes {
			return fails(q)
		}
		for range 2 * goes {
			if fails(q) {
				return true
			}
		}
		return false
	}
	defer func() {
		if always < goes {
			d.what = fmt.Sprintf("(not each time: %d of %d) %s", always, goes, d.what)
		}
	}()
	for again := true; again; {
		again = false
		for i := len(p.steps) - 1; i >= 0; i-- {
			if i < len(p.steps) && try(p.without(i)) {
				again = true
			}
		}
		for i := range p.steps {
			for k := len(p.steps[i].cmds) - 1; k >= 0 && len(p.steps[i].cmds) > 1; k-- {
				q := p.with(i, func(s *samenessStep) { s.cmds = slices.Delete(slices.Clone(s.cmds), k, k+1) })
				again = try(q) || again
			}
			for k := range p.steps[i].cmds { // the pairs of a set
				for w := p.steps[i].cmds[k].Words; w[0] == "set" && len(w) >= 5; w = w[:len(w)-2] {
					q := p.with(i, func(s *samenessStep) {
						s.cmds = slices.Clone(s.cmds)
						s.cmds[k].Words = slices.Delete(slices.Clone(s.cmds[k].Words), len(w)-2, len(w))
					})
					again = try(q) || again
				}
			}
			for _, less := range []func(s *samenessStep){func(s *samenessStep) { s.both = false }, func(s *samenessStep) { s.look = false }, func(s *samenessStep) { s.save = false }} {
				if q := p.with(i, less); !reflect.DeepEqual(q.steps[i], p.steps[i]) {
					again = try(q) || again
				}
			}
		}
		if p.disk {
			q := *p
			q.disk = false
			again = try(&q) || again
		}
	}
	return p, d
}

func (p *samenessRun) with(i int, change func(s *samenessStep)) *samenessRun {
	q := *p
	q.steps, q.want = slices.Clone(p.steps), nil
	change(&q.steps[i])
	return &q
}

// without is the run without a step: those made on what it left are made on what it began with.
func (p *samenessRun) without(i int) *samenessRun {
	q := *p
	q.steps, q.want = slices.Clone(p.steps[:i]), nil
	for _, s := range p.steps[i+1:] {
		switch {
		case s.from == i+1:
			s.from = p.steps[i].from
		case s.from > i+1:
			s.from--
		}
		q.steps = append(q.steps, s)
	}
	return &q
}

func (p *samenessRun) script() string {
	var out strings.Builder
	for i, s := range p.steps {
		note := ""
		if s.from != i {
			note += fmt.Sprintf(", on what step %d left", s.from)
		}
		for what, on := range map[string]bool{", its file asked for": s.save, ", looked at": s.look, ", while two ask for the file before it": s.both} {
			if on {
				note += what
			}
		}
		if note != "" || len(p.steps) > 1 {
			fmt.Fprintf(&out, "# step %d%s\n", i+1, note)
		}
		for _, c := range s.cmds {
			fmt.Fprint(&out, c)
			if c.JSON {
				fmt.Fprint(&out, "  # as JSON")
			}
			fmt.Fprintln(&out)
		}
	}
	return out.String()
}

// report tells of a failure, and keeps what shows it.
func (p *samenessRun) report(d *samenessDiff) string {
	kept, err := os.MkdirTemp("", fmt.Sprintf("sameness-%d-", p.seed))
	if err == nil {
		err = cmp.Or(os.WriteFile(filepath.Join(kept, p.start.name), p.start.data, 0o644), os.WriteFile(filepath.Join(kept, "script.txt"), []byte(p.script()), 0o644))
	}
	if err != nil {
		kept = err.Error()
	}
	return fmt.Sprintf("SEED=%d ROUNDS=1: from %s, %s, at step %d: %s\n--- the fewest commands that show it (%s):\n%s---", p.seed, p.start.from, d.kind, d.step, d.what, kept, p.script())
}

// A faultOfToday is a fault that was there before the test: a run ends where it meets one.
// Take a line out with the fault it names; keep each as narrow as the fault is.
type faultOfToday struct {
	name string
	is   func(d *samenessDiff) bool
}

var faultsOfToday = []faultOfToday{
	{"a refusal names one of several dynamic arrays, another each time", func(d *samenessDiff) bool {
		// internal/fuzz/testdata/pool/xlsxwriter-29.xlsx: move Data!4:5 Data!21:22, some times over;
		// so does copy --values onto part of several.
		m := arrayNamed.FindAllString(d.what, -1)
		return (d.kind == "answer" || d.kind == "disk" || d.kind == "editors") && len(m) == 2 && m[0] != m[1]
	}},
	{"Change.Cells leaves out formulas whose result is not known now, at times", func(d *samenessDiff) bool {
		// review.xlsx: set Side!D3 =B9/0, six more changes, After.Bytes(), Cells(): B9 to B12 are not in it.
		// arrays_inside.xlsx: link S!F3 https://example.com/, set S!A3 "=SUM(D2:E2)": E1 is, or is not.
		return d.kind == "answer" && strings.HasPrefix(d.what, unknownLeftOut)
	}},
	{"cells a table takes in as they are typed have the line below them with the full editor alone", func(d *samenessDiff) bool {
		// Of a table to row 61, whose cells have a bottom border: set S!A61:E63 5.
		m := twoLooks.FindStringSubmatch(d.what)
		return d.kind == "editors" && m != nil && lineSaid.ReplaceAllString(m[1], "") == lineSaid.ReplaceAllString(m[2], "")
	}},
	{"a number format given to cells of a filtered sheet widens their column with the full editor alone", func(d *samenessDiff) bool {
		// SEED=61072: filter Sum "E contains a" hides all rows of A3:G12, then style Sum!12:13
		// format=general: column A, of texts alone, is 9.15 wide.
		return d.kind == "editors" && strings.Contains(d.what, "the edit should leave column ") && strings.Contains(d.what, " with the width ") &&
			slices.ContainsFunc(d.cmds, func(c sheets.Command) bool {
				return c.Words[0] == "style" && slices.ContainsFunc(c.Words, func(w string) bool { return strings.HasPrefix(w, "format=") })
			})
	}},
	{"rows deleted out of merged cells leave a merge of one cell with the streaming editor", func(d *samenessDiff) bool {
		// style S!B5:B6 merge, rows delete S!2:5: <mergeCell ref="B2"/>.
		return d.kind == "editors" && oneMerged.MatchString(d.what)
	}},
	{"merged cells that lie over one another, which Excel refuses, stay with the streaming editor and are joined or dropped by the full one", func(d *samenessDiff) bool {
		// refused.xlsx, the one start with such cells: set Data!B1 5.
		return d.kind == "editors" && d.refused
	}},
	{"a fill into the row below an Excel table has the table take the row in with the full editor alone", func(d *samenessDiff) bool {
		// A table A1:G10: fill Data!C11:G11 2026-01-31.
		return d.kind == "editors" && strings.Contains(d.what, "file holds table ") && slices.ContainsFunc(d.cmds, func(c sheets.Command) bool { return c.Words[0] == "fill" })
	}},
	{"by nature: a formula's result the streaming editor does not vouch for, and says so, where the full one computes it again", func(d *samenessDiff) bool {
		return d.kind == "editors" && oneUnknown.MatchString(d.what)
	}},
}

var (
	twoLooks = regexp.MustCompile(`the streaming editor's file styles it \[([^]]*)\], the full editor's \[([^]]*)\]`)
	lineSaid = regexp.MustCompile(`(?:, )?(?:top|bottom) \w+ [0-9A-F]+|^plain$`)
)

var oneMerged = regexp.MustCompile(`the streaming editor's file holds merge [A-Z]+[0-9]+ `)

var arrayNamed = regexp.MustCompile(`the (?:dynamic )?array formula in [A-Z]+\d+`)

var oneUnknown = regexp.MustCompile(`: stream holds .*\(pending\), full holds [^(]*$|: stream holds [^(]*, full holds .*\(pending\)$`)

func knownFault(d *samenessDiff) string {
	for _, f := range faultsOfToday {
		if f.is(d) {
			return f.name
		}
	}
	return ""
}

// Moving the last cell off row 4 leaves it empty. Later edits of another
// sheet must leave the same rows whether or not each version was reopened.
func TestSamenessEmptiedRow(t *testing.T) {
	w, err := sheets.New("rows.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	start, err := w.Run(sheets.Cmd("set", "S!A2", "3", "S!A3", "7", "S!A4", "8",
		"T!A1", "count", "T!A2", "1", "T!A3", "2"))
	if err != nil {
		t.Fatal(err)
	}
	data, err := start.After.Bytes()
	if err != nil {
		t.Fatal(err)
	}
	p := samenessRun{start: startBook{"rows.xlsx", "rows", data}}
	for _, c := range []sheets.Command{
		sheets.Cmd("move", "S!4:4", "S!1:1"),
		sheets.Cmd("filter", "T!A1:A3", "A blank"),
		sheets.Cmd("view", "T", "--freeze", "2"),
	} {
		p.steps = append(p.steps, samenessStep{from: len(p.steps), cmds: []sheets.Command{c}})
	}
	if d := p.judge(new(samenessCounts)); d != nil {
		t.Fatalf("step %d: %s", d.step, d.what)
	}
	for i, x := range p.want[1:] {
		if x.err != nil || !x.c.Changed() {
			t.Fatalf("step %d did not change the workbook: %v", i+1, x.err)
		}
	}
}

// Deleting the last rich string can let a later command take the rowless
// path on disk. A held workbook still has the layout from before deletion.
func TestAfterLastRichString(t *testing.T) {
	for _, tc := range []struct {
		seed      int64
		set, next []string
	}{
		{8088065693251328514, []string{"set", "Data!J67:L71", ""}, []string{"link", "Sum!I40", "https://example.com/x?a=1&b=2"}},
		{3247036917933969435, []string{"set", "Sum!F2:H11", "1709", "--raw"}, []string{"style", "'Net prices'!S117:S126", "indent=2", "italic"}},
	} {
		data, err := madeBook(rand.New(rand.NewSource(tc.seed)))
		if err != nil {
			t.Fatal(err)
		}
		p := samenessRun{start: startBook{name: "made.xlsx", data: data}, steps: []samenessStep{
			{cmds: []sheets.Command{{Words: tc.set}}},
			{from: 1, cmds: []sheets.Command{{Words: tc.next}}},
		}}
		if d := p.judge(&samenessCounts{}); d != nil {
			t.Errorf("%d: %s", tc.seed, d.what)
		}
	}
}

// A slot left empty by a copy and validation IDs on a filtered sheet
// must survive a second save in either editor and in a batch.
func TestSavedAfterCopyOrFilter(t *testing.T) {
	for _, tc := range []struct {
		file  string
		steps [][][]string
	}{
		{"internal/fuzz/testdata/pool/xlsxwriter-01.xlsx", [][][]string{
			{{"copy", "Calc!C4", "Calc!B1"}},
			{{"style", "Calc!C:C", "wrap", "border=outline:medium:red"}, {"set", "Calc!F1:F5", "=A1-Data!D1"}},
			{{"cols", "insert", "Data!AM:AM", "-n", "3"}},
		}},
		{"internal/xlsx/testdata/edits/calc-excel.xlsx", [][][]string{
			{{"filter", "FGrow!A2:J18", "E not blank"}, {"set", "FGrow!F2", "FALSE"}, {"style", "FCols!B9", "underline"}, {"set", "FAbove!B4", "232.125"}},
		}},
	} {
		data, err := os.ReadFile(tc.file)
		if err != nil {
			t.Fatal(err)
		}
		p := samenessRun{start: startBook{name: "saved.xlsx", data: data}, disk: true}
		for i, steps := range tc.steps {
			s := samenessStep{from: i, save: true}
			for _, words := range steps {
				s.cmds = append(s.cmds, sheets.Command{Words: words})
			}
			p.steps = append(p.steps, s)
		}
		if d := p.judge(&samenessCounts{}); d != nil {
			t.Errorf("%s: %s", tc.file, d.what)
		}
		for _, v := range p.want {
			if v.err != nil {
				t.Error(v.err)
			}
		}
	}
}
