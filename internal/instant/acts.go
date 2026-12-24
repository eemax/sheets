package main

import (
	"bufio"
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"regexp"
	"runtime"
	"slices"
	"strconv"
	"strings"
	"syscall"
	"time"

	"github.com/eemax/sheets"
)

// With -acts, instant measures every command that edits (the list is in actlist.go),
// on a plain book and a rich one, in two ways:
//
//	held   Run on a workbook a program holds, opened and drawn; then what a program
//	       asks after it: Change.Cells, Change.Restyled, View, 600 cells, Bytes
//	file   the command line on a file, each time a new copy with a cache of its own
//
//	GOMAXPROCS=4 go run ./internal/instant -acts -n 1 -rows 100000 -json before.json
//	GOMAXPROCS=4 go run ./internal/instant -acts -only 'rows|cols' -beside before.json
//	go run ./internal/instant -acts -show after.json -beside before.json
//
// Acts that are held run one after the other on the same opened book, which none of them
// changes, in a process that is killed when one takes too long; the next acts have a
// new one. What -json names is added to, act by act, so a run can be made in parts.

// How long something took, in milliseconds.
type spent struct{ Clock, CPU float64 }

// A sample is one time an act was run.
type sample struct {
	Run                                  spent
	Cells, Restyled, View, Screen, Bytes spent // what is asked after it, held
}

func (s sample) asked() spent {
	var sum spent
	for _, x := range []spent{s.Cells, s.Restyled, s.View, s.Screen, s.Bytes} {
		sum.Clock += x.Clock
		sum.CPU += x.CPU
	}
	return sum
}

// An outcome is what one act came to on one book, one way: the middle of its times.
type outcome struct {
	Kind   string
	Rows   int
	Way    string
	Act    string
	Times  int
	Middle sample
	Failed string `json:",omitempty"` // refused, crashed or over the limit, and why
}

func (o outcome) same(x outcome) bool {
	return o.Kind == x.Kind && o.Rows == x.Rows && o.Way == x.Way && o.Act == x.Act
}

// A kept run, as -json writes it: its parts say when and how busy the machine was.
type kept struct {
	Parts    []part
	Outcomes []outcome
}

type part struct {
	Began, Ended         time.Time
	LoadBefore, LoadLast string
	Processors           int
	Args                 []string
}

func (k *kept) put(o outcome) {
	if i := slices.IndexFunc(k.Outcomes, o.same); i >= 0 {
		k.Outcomes[i] = o
	} else {
		k.Outcomes = append(k.Outcomes, o)
	}
}

func (k *kept) get(o outcome) (outcome, bool) {
	if i := slices.IndexFunc(k.Outcomes, o.same); i >= 0 {
		return k.Outcomes[i], true
	}
	return o, false
}

func readKept(name string) (*kept, error) {
	k := &kept{}
	data, err := os.ReadFile(name)
	if err == nil {
		err = json.Unmarshal(data, k)
	}
	return k, err
}

func (k *kept) write(name string) error {
	data, err := json.MarshalIndent(k, "", " ")
	if err != nil {
		return err
	}
	return os.WriteFile(name, append(data, '\n'), 0o644)
}

type actFlags struct {
	on                       *bool
	rows, kinds, ways, only  *string
	limit                    *time.Duration
	json, beside, show, held *string
}

func newActFlags() actFlags {
	return actFlags{
		on:     flag.Bool("acts", false, "measure every editing command instead (3 times each without -n)"),
		rows:   flag.String("rows", "20000,100000", "with -acts: the sizes of the books"),
		kinds:  flag.String("kind", "plain,rich", "with -acts: the kinds of books"),
		ways:   flag.String("way", "held,file", "with -acts: on a workbook held, or a file"),
		only:   flag.String("only", "", "with -acts: the acts whose names this regexp matches ("+setCell+" always is)"),
		limit:  flag.Duration("limit", time.Minute, "with -acts: one that takes longer is stopped"),
		json:   flag.String("json", "", "with -acts: keep the outcomes in this file, beside those there"),
		beside: flag.String("beside", "", "with -acts: print a kept run beside this one"),
		show:   flag.String("show", "", "with -acts: print this kept run, and measure nothing"),
		held:   flag.String("held", "", ""), // the process that runs the acts, on this file
	}
}

// actsMain is -acts: a run, or the process that holds a book for one.
func actsMain(f actFlags, times int) error {
	if *f.held != "" {
		rows, err := strconv.Atoi(*f.rows)
		if err != nil {
			return err
		}
		return holdActs(*f.held, *f.kinds, rows, times, os.Stdin, os.Stdout)
	}
	given := false
	flag.Visit(func(x *flag.Flag) { given = given || x.Name == "n" })
	if !given {
		times = 3
	}
	if times < 1 {
		return errors.New("-n: once or more")
	}
	return runActs(f, times)
}

// runActs prints a kept run, or makes one.
func runActs(f actFlags, times int) error {
	var before *kept
	var err error
	if *f.beside != "" {
		if before, err = readKept(*f.beside); err != nil {
			return err
		}
	}
	if *f.show == "" {
		return measureActs(f, times, before)
	}
	return showKept(f, before)
}

// showKept prints a kept run, or those of its acts the flags are about.
func showKept(f actFlags, before *kept) error {
	k, err := readKept(*f.show)
	if err != nil {
		return err
	}
	only, err := regexp.Compile(*f.only)
	if err != nil {
		return err
	}
	for _, p := range k.Parts {
		fmt.Printf("%s to %s on %d processors, load %s, then %s\n", p.Began.Format("2006-01-02 15:04"), p.Ended.Format("15:04"), p.Processors, p.LoadBefore, p.LoadLast)
	}
	about := func(o outcome) bool {
		return among(*f.kinds, o.Kind) && among(*f.ways, o.Way) && among(*f.rows, strconv.Itoa(o.Rows))
	}
	shown := &kept{}
	for _, o := range k.Outcomes {
		if about(o) && (o.Act == setCell || only.MatchString(o.Act)) {
			shown.put(o)
		}
	}
	printAll(os.Stdout, shown, before)
	return nil
}

// among tells whether a list with commas has x.
func among(list, x string) bool { return slices.Contains(strings.Split(list, ","), x) }

func measureActs(f actFlags, times int, before *kept) error {
	some, err := chosen(*f.only)
	if err != nil {
		return err
	}
	var sizes []int
	for _, s := range strings.Split(*f.rows, ",") {
		n, err := strconv.Atoi(s)
		if err != nil || n < 100 {
			return fmt.Errorf("-rows %s: 100 or more, as 20000,100000", s)
		}
		sizes = append(sizes, n)
	}
	for _, x := range [][2]string{{*f.kinds, "plain,rich"}, {*f.ways, "held,file"}} {
		for _, s := range strings.Split(x[0], ",") {
			if !among(x[1], s) {
				return fmt.Errorf("%q: %s", s, x[1])
			}
		}
	}
	all := &kept{}
	if *f.json != "" {
		if all, err = readKept(*f.json); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt, syscall.SIGTERM)
	defer stop()
	dir, err := os.MkdirTemp("", "instant")
	if err != nil {
		return err
	}
	defer os.RemoveAll(dir)
	binary := filepath.Join(dir, "sheets")
	if among(*f.ways, "file") {
		if out, err := exec.CommandContext(ctx, "go", "build", "-o", binary, "github.com/eemax/sheets/cmd/sheets").CombinedOutput(); err != nil {
			return fmt.Errorf("building sheets: %w\n%s", err, out)
		}
		// macOS looks a new program over the first time it runs, which is not an act's.
		if err := exec.CommandContext(ctx, binary, "--version").Run(); err != nil {
			return err
		}
	}

	this := part{Began: time.Now(), LoadBefore: load(), Processors: runtime.GOMAXPROCS(0), Args: os.Args[1:]}
	fmt.Printf("%d processors, load %s; milliseconds, the middle of %d\n", this.Processors, this.LoadBefore, times)
	now := &kept{}
	add := func(o outcome) error {
		now.put(o)
		all.put(o)
		if *f.json == "" {
			return nil
		}
		return all.write(*f.json) // each time: a run that is stopped keeps what it has
	}
	for _, rows := range sizes {
		for _, kind := range strings.Split(*f.kinds, ",") {
			data, err := bookOf(kind, rows)
			if err != nil {
				return fmt.Errorf("making the %s book: %w", kind, err)
			}
			b := actBook{kind: kind, rows: rows, at: filepath.Join(dir, fmt.Sprintf("%s-%d.xlsx", kind, rows)), holds: os.Args[0], binary: binary}
			if err := os.WriteFile(b.at, data, 0o600); err != nil {
				return err
			}
			for _, way := range strings.Split(*f.ways, ",") {
				mine := slices.DeleteFunc(slices.Clone(some), func(a act) bool {
					return a.kind != "" && a.kind != kind || a.way != "" && a.way != way
				})
				run := b.held
				if way == "file" {
					run = b.file
				}
				if err := run(ctx, mine, times, *f.limit, add); err != nil {
					return err
				}
				if ctx.Err() != nil {
					return errors.New("stopped")
				}
				printOne(os.Stdout, now, before, outcome{Kind: kind, Rows: rows, Way: way})
			}
		}
	}
	this.Ended, this.LoadLast = time.Now(), load()
	fmt.Printf("\nload %s at the end, after %s\n", this.LoadLast, this.Ended.Sub(this.Began).Round(time.Second))
	if *f.json == "" {
		return nil
	}
	all.Parts = append(all.Parts, this)
	return all.write(*f.json)
}

// chosen are the acts whose names match, and the one they are held against.
func chosen(only string) ([]act, error) {
	re, err := regexp.Compile(only)
	if err != nil {
		return nil, err
	}
	some := slices.DeleteFunc(slices.Clone(acts), func(a act) bool { return a.name != setCell && !re.MatchString(a.name) })
	if len(some) == 1 && !re.MatchString(setCell) {
		return nil, fmt.Errorf("-only %s: no act is called that", only)
	}
	return some, nil
}

var holes = regexp.MustCompile(`\{(mid|end)(\+\d+)?\}`)

// bookOf makes a book: the rich one with the package's own commands.
func bookOf(kind string, rows int) ([]byte, error) {
	if kind == "plain" {
		return xlsxOf(heads, rows, product), nil
	}
	w, err := sheets.Open("rich.xlsx", xlsxOf(append(slices.Clone(heads[:11]), "Total"), rows, richRow))
	if err != nil {
		return nil, err
	}
	cmds, err := sheets.Parse(fillIn(richWith, kind, rows))
	if err != nil {
		return nil, err
	}
	c, err := w.Run(cmds...)
	if err != nil {
		return nil, err
	}
	return c.After.Bytes()
}

// An actBook is a book the acts are tried on.
type actBook struct {
	kind   string
	rows   int
	at     string
	holds  string // the program that holds it: this one
	binary string // the command line, for acts on the file
}

func (b actBook) outcome(way string, a act, samples []sample, failed string) outcome {
	return outcome{Kind: b.kind, Rows: b.rows, Way: way, Act: a.name, Times: len(samples), Middle: middle(samples), Failed: failed}
}

// middle takes the middle one of every number by itself.
func middle(samples []sample) (m sample) {
	if len(samples) == 0 {
		return m
	}
	of := func(at func(*sample) *float64) {
		var v []float64
		for i := range samples {
			v = append(v, *at(&samples[i]))
		}
		slices.Sort(v)
		*at(&m) = v[len(v)/2]
	}
	for _, x := range []func(*sample) *spent{
		func(s *sample) *spent { return &s.Run }, func(s *sample) *spent { return &s.Cells }, func(s *sample) *spent { return &s.Restyled },
		func(s *sample) *spent { return &s.View }, func(s *sample) *spent { return &s.Screen }, func(s *sample) *spent { return &s.Bytes },
	} {
		of(func(s *sample) *float64 { return &x(s).Clock })
		of(func(s *sample) *float64 { return &x(s).CPU })
	}
	return m
}

// A line is what the process that runs the acts tells: what it is about to do, or
// what came of it.
type line struct {
	Doing  string `json:",omitempty"`
	Sample *sample
	Failed string `json:",omitempty"`
}

// held runs acts in processes of their own: one for all, but for a new one after an act
// that was stopped or crashed.
func (b actBook) held(ctx context.Context, some []act, times int, limit time.Duration, add func(outcome) error) error {
	for len(some) > 0 {
		done, err := b.heldPart(ctx, some, times, limit, add)
		if err != nil || ctx.Err() != nil {
			return err
		}
		some = some[done:]
	}
	return nil
}

// heldPart runs acts until one takes the process with it, and tells how many are done.
func (b actBook) heldPart(ctx context.Context, some []act, times int, limit time.Duration, add func(outcome) error) (done int, err error) {
	ctx, kill := context.WithCancel(ctx)
	defer kill()
	cmd := exec.CommandContext(ctx, b.holds, "-acts", "-held", b.at, "-kind", b.kind, "-rows", strconv.Itoa(b.rows), "-n", strconv.Itoa(times))
	names := make([]string, len(some))
	for i, a := range some {
		names[i] = a.name
	}
	cmd.Stdin = strings.NewReader(strings.Join(names, "\n"))
	var stderr bytes.Buffer
	cmd.Stderr = &stderr
	out, err := cmd.StdoutPipe()
	if err != nil {
		return 0, err
	}
	if err := cmd.Start(); err != nil {
		return 0, err
	}
	lines := make(chan line)
	go func() {
		defer close(lines)
		for r := json.NewDecoder(out); ; {
			var l line
			if r.Decode(&l) != nil {
				return
			}
			select {
			case lines <- l:
			case <-ctx.Done():
				return
			}
		}
	}()

	var samples []sample
	doing, over := "opening", time.NewTimer(limit)
	finish := func(failed string) error {
		err := add(b.outcome("held", some[done], samples, failed))
		done, samples = done+1, nil
		return err
	}
	for done < len(some) {
		select {
		case l, ok := <-lines:
			if !ok {
				err := cmd.Wait()
				if ctx.Err() != nil {
					return done, nil
				}
				err = finish(fmt.Sprintf("crashed while %s: %s", doing, lastWords(stderr.Bytes(), err)))
				return done, err
			}
			if l.Doing != "" {
				doing = l.Doing
				over.Reset(limit)
				continue
			}
			if l.Sample != nil {
				samples = append(samples, *l.Sample)
			}
			if l.Failed != "" || len(samples) == times {
				if err := finish(l.Failed); err != nil {
					return done, err
				}
			}
		case <-over.C:
			kill()
			_ = cmd.Wait()
			err := finish(fmt.Sprintf("over %s while %s", limit, doing))
			return done, err
		}
	}
	return done, cmd.Wait()
}

// lastWords is the line of what a process printed that says why it ended.
func lastWords(printed []byte, err error) string {
	for _, s := range strings.Split(string(printed), "\n") {
		if s = strings.TrimSpace(s); strings.HasPrefix(s, "panic:") || strings.HasPrefix(s, "fatal error:") || strings.HasPrefix(s, "instant:") {
			return s
		}
	}
	return fmt.Sprint(err)
}

// holdActs is the process that holds the book at a path, and runs the acts named on r
// on it.
func holdActs(at, kind string, rows, times int, r io.Reader, w io.Writer) error {
	out := json.NewEncoder(w)
	var some []act
	for s := bufio.NewScanner(r); s.Scan(); {
		some = append(some, acts[slices.IndexFunc(acts, func(a act) bool { return a.name == s.Text() })])
	}
	data, err := os.ReadFile(at)
	if err != nil {
		return err
	}
	book, err := drawn(filepath.Base(at), data)
	if err != nil {
		return err
	}
	// What only the first edit of a book works out is not the first act's.
	if c, err := book.Run(sheets.Cmd("set", "Products!A3", "warm")); err != nil {
		return err
	} else if _, err = c.After.Bytes(); err != nil {
		return err
	}
	for _, a := range some {
		on := book
		if a.first != "" {
			_ = out.Encode(line{Doing: "making ready"})
			on, err = prepared(book, a, kind, rows)
		}
		cmds, bad := a.commands(kind, rows)
		if err = errors.Join(err, bad); err != nil {
			_ = out.Encode(line{Failed: "not made ready: " + oneLine(err.Error())})
			continue
		}
		for range times {
			s, err := runHeld(on, cmds, func(doing string) { _ = out.Encode(line{Doing: doing}) })
			if err != nil {
				_ = out.Encode(line{Failed: "refused: " + oneLine(err.Error())})
				break
			}
			_ = out.Encode(line{Sample: &s})
		}
	}
	return nil
}

// drawn opens a book and has it as a program has it that showed it for a while.
func drawn(name string, data []byte) (*sheets.Workbook, error) {
	w, err := sheets.Open(name, data)
	if err != nil {
		return nil, err
	}
	w.Ready()
	_, err = w.View("Products")
	screen(w, "Products")
	return w, err
}

// prepared is the book with what an act needs done, opened anew.
func prepared(book *sheets.Workbook, a act, kind string, rows int) (*sheets.Workbook, error) {
	cmds, err := sheets.Parse(fillIn(a.first, kind, rows))
	if err != nil {
		return nil, err
	}
	c, err := book.Run(cmds...)
	if err != nil {
		return nil, err
	}
	data, err := c.After.Bytes()
	if err != nil {
		return nil, err
	}
	return drawn(book.Name(), data)
}

// runHeld runs an act once, and asks after it.
func runHeld(on *sheets.Workbook, cmds []sheets.Command, tell func(doing string)) (s sample, err error) {
	runtime.GC()
	time.Sleep(50 * time.Millisecond) // what the act before left to work on is done
	tell("running")
	var c *sheets.Change
	s.Run = timed(func() { c, err = on.Run(cmds...) })
	if err != nil {
		return s, err
	}
	tell("being asked after")
	sheet := "Products"
	if !slices.Contains(c.After.Sheets(), sheet) {
		sheet = c.After.Sheets()[0]
	}
	s.Cells = timed(func() { c.Cells() })
	s.Restyled = timed(func() { c.Restyled() })
	s.View = timed(func() { _, err = c.After.View(sheet) })
	s.Screen = timed(func() { screen(c.After, sheet) })
	s.Bytes = timed(func() {
		if _, bad := c.After.Bytes(); bad != nil {
			err = errors.Join(err, bad)
		}
	})
	return s, err
}

func timed(do func()) spent {
	was, _ := used()
	t := time.Now()
	do()
	d := time.Since(t)
	now, _ := used()
	return spent{Clock: ms(d), CPU: ms(now - was)}
}

func ms(d time.Duration) float64 { return d.Seconds() * 1e3 }

// file runs acts with the command line, each time on a copy of the book.
func (b actBook) file(ctx context.Context, some []act, times int, limit time.Duration, add func(outcome) error) error {
	for _, a := range some {
		var samples []sample
		failed := ""
		for range times {
			took, why, err := b.fileOnce(ctx, a, limit)
			if err != nil || ctx.Err() != nil {
				return err
			}
			if failed = why; failed != "" {
				break
			}
			samples = append(samples, sample{Run: took})
		}
		if err := add(b.outcome("file", a, samples, failed)); err != nil {
			return err
		}
	}
	return nil
}

// fileOnce is one time of one act. failed says why it came to nothing.
func (b actBook) fileOnce(ctx context.Context, a act, limit time.Duration) (took spent, failed string, err error) {
	dir, err := os.MkdirTemp(filepath.Dir(b.at), "once")
	if err != nil {
		return took, "", err
	}
	defer os.RemoveAll(dir)
	data, err := os.ReadFile(b.at)
	if err != nil {
		return took, "", err
	}
	book := filepath.Join(dir, "book.xlsx")
	if err := os.WriteFile(book, data, 0o600); err != nil {
		return took, "", err
	}
	if a.first != "" {
		if _, failed, err = b.commandLine(ctx, limit, book, []string{"do", book}, fillIn(a.first, b.kind, b.rows)); failed != "" || err != nil {
			return took, "not made ready: " + failed, err
		}
	}
	args, input, err := a.args(book, b.kind, b.rows)
	if err != nil {
		return took, "", err
	}
	return b.commandLine(ctx, limit, book, args, input)
}

// args are an act's words on the command line; several commands are a script of do.
func (a act) args(book, kind string, rows int) (args []string, input string, err error) {
	cmds, err := a.commands(kind, rows)
	if err != nil {
		return nil, "", err
	}
	if len(cmds) > 1 {
		return []string{"do", book}, fillIn(a.do, kind, rows), nil
	}
	words, verb := cmds[0].Words, 1
	if slices.Contains([]string{"rows", "cols", "sheet", "chart", "table"}, words[0]) {
		verb = 2
	}
	return slices.Concat(words[:verb], []string{book}, words[verb:]), cmds[0].Input, nil
}

func (b actBook) commandLine(ctx context.Context, limit time.Duration, book string, args []string, input string) (took spent, failed string, err error) {
	within, cancel := context.WithTimeout(ctx, limit)
	defer cancel()
	cmd := exec.CommandContext(within, b.binary, args...)
	cmd.Env = append(os.Environ(), "SHEETS_CACHE_DIR="+filepath.Join(filepath.Dir(book), "cache"))
	cmd.Stdin = strings.NewReader(input)
	var stderr bytes.Buffer
	cmd.Stderr = &stderr
	t := time.Now()
	err = cmd.Run()
	took.Clock = ms(time.Since(t))
	if cmd.ProcessState == nil {
		return took, "", err // it never began
	}
	took.CPU = ms(cmd.ProcessState.UserTime() + cmd.ProcessState.SystemTime())
	switch {
	case ctx.Err() != nil || err == nil:
		return took, "", nil
	case within.Err() != nil:
		return took, fmt.Sprintf("over %s while running", limit), nil
	case bytes.Contains(stderr.Bytes(), []byte("goroutine ")):
		return took, "crashed while running: " + lastWords(stderr.Bytes(), err), nil
	}
	return took, "refused: " + oneLine(strings.TrimPrefix(stderr.String(), "error: ")), nil
}

func oneLine(s string) string { return strings.Join(strings.Fields(s), " ") }

// load is how busy the machine is, as uptime says it: over 1, 5 and 15 minutes.
func load() string {
	out, _ := exec.Command("uptime").Output()
	if _, after, ok := strings.Cut(string(out), "load average"); ok {
		return strings.TrimSpace(strings.TrimLeft(after, "s: "))
	}
	return "unknown"
}

// printAll prints a kept run, a table for each book and way.
func printAll(w io.Writer, k, before *kept) {
	var seen []outcome
	for _, o := range k.Outcomes {
		o = outcome{Kind: o.Kind, Rows: o.Rows, Way: o.Way}
		if !slices.Contains(seen, o) {
			seen = append(seen, o)
			printOne(w, k, before, o)
		}
	}
}

// printOne prints the acts of one book and way, beside those of before if there are any.
func printOne(w io.Writer, k, before *kept, of outcome) {
	fmt.Fprintf(w, "\n%s, %d rows, %s\n", of.Kind, of.Rows, of.Way)
	switch {
	case before != nil:
		fmt.Fprintf(w, "%-31s%s%s", "", heading("run"), heading("cpu"))
		if of.Way == "held" {
			fmt.Fprint(w, heading("asked"))
		}
	case of.Way == "held":
		fmt.Fprintf(w, "%-31s%8s%8s%8s  |%8s%8s%8s%8s%8s", "", "run", "cpu", "x set", "cells", "looks", "view", "screen", "bytes")
	default:
		fmt.Fprintf(w, "%-31s%8s%8s%8s", "", "run", "cpu", "x set")
	}
	fmt.Fprintln(w)
	set := of
	set.Act = setCell
	set, _ = k.get(set)
	for _, o := range k.Outcomes {
		if o.Kind != of.Kind || o.Rows != of.Rows || o.Way != of.Way {
			continue
		}
		fmt.Fprintf(w, "%-31s", o.Act)
		if before != nil {
			was, _ := before.get(outcome{Kind: o.Kind, Rows: o.Rows, Way: o.Way, Act: o.Act})
			printBeside(w, was, o)
		} else {
			printAlone(w, o, set)
		}
		fmt.Fprintln(w)
	}
}

func heading(of string) string { return fmt.Sprintf("  |%10s%8s%7s", of+" was", "now", "ratio") }

func printAlone(w io.Writer, o, set outcome) {
	if o.Failed != "" {
		fmt.Fprint(w, "  ", short(o.Failed))
		return
	}
	m := o.Middle
	fmt.Fprintf(w, "%8s%8s%8s", number(m.Run.Clock), number(m.Run.CPU), ratio(set, o, func(s sample) float64 { return s.Run.Clock }))
	if o.Way == "held" {
		fmt.Fprint(w, "  |")
		for _, x := range []spent{m.Cells, m.Restyled, m.View, m.Screen, m.Bytes} {
			fmt.Fprintf(w, "%8s", number(x.Clock))
		}
	}
}

func printBeside(w io.Writer, was, now outcome) {
	parts := []func(sample) float64{func(s sample) float64 { return s.Run.Clock }, func(s sample) float64 { return s.Run.CPU }}
	if now.Way == "held" {
		parts = append(parts, func(s sample) float64 { return s.asked().Clock })
	}
	for _, of := range parts {
		fmt.Fprintf(w, "  |%10s%8s%7s", figure(was, of), figure(now, of), ratio(was, now, of))
	}
	if now.Failed != "" {
		fmt.Fprint(w, "  now ", short(now.Failed))
	} else if was.Failed != "" {
		fmt.Fprint(w, "  was ", short(was.Failed))
	}
}

// measured tells whether an outcome has numbers.
func (o outcome) measured() bool { return o.Failed == "" && o.Times > 0 }

func figure(o outcome, of func(sample) float64) string {
	if !o.measured() {
		return "-"
	}
	return number(of(o.Middle))
}

// ratio is how many times a one b is.
func ratio(a, b outcome, of func(sample) float64) string {
	if !a.measured() || !b.measured() || of(a.Middle) == 0 {
		return "-"
	}
	r := of(b.Middle) / of(a.Middle)
	if r >= 100 {
		return fmt.Sprintf("%.0f", r)
	}
	return fmt.Sprintf("%.2f", r)
}

func number(ms float64) string {
	if ms < 10 {
		return fmt.Sprintf("%.1f", ms)
	}
	return fmt.Sprintf("%.0f", ms)
}

func short(s string) string {
	if r := []rune(s); len(r) > 100 {
		return string(r[:100]) + "…"
	}
	return s
}
