package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io/fs"
	"maps"
	"slices"
	"strings"
	"time"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
)

// Commands on a workbook a program holds (the package sheets at the module's
// root). They are the command line's, run on a file that is nowhere on disk:
// it is routed to the program's State under a path of its own, which is taken
// off whatever is printed. So nothing here knows what any command does.

// HeldStep is one command, without "sheets" and the file.
type HeldStep struct {
	Args  []string
	Input []byte // what the command reads from stdin; nil for nothing
	JSON  bool
	Files map[string][]byte // those the command names, by the name it uses
	Ways  map[string]any    // how those of them that are CSV files are written, where that is known
}

// HeldRun is what commands did to a workbook.
type HeldRun struct {
	// Steps are the commands as they were run.
	Steps []HeldStep
	// Said is what each printed; Failed, whether a check found problems, for
	// which the command line exits with 1.
	Said   [][]byte
	Failed []bool
	// Made are the files each wrote, by the name it was told.
	Made []map[string][]byte
	Ways []map[string]any // how those of them that are CSV files are written
	// Offers are what each suggests to do, with the commands for it.
	Offers [][]Offer
	// After is the workbook they left: the one given when none changed it.
	After *xlsx.State
	// Note says what was wrong with the file before, if anything.
	Note string
	// Went is where they put the cells, in order. It includes moves of
	// empty places that leave the file unchanged, but not dry runs.
	Went []xlsx.Went

	name string
	// Starts are the workbook each command began on, and Upto how many of Went had
	// gone by its end.
	Starts []*xlsx.State
	Upto   []int
	tookBy []int // of session.took

	dir, path string // dir + name
	before    *xlsx.State
	saves     []*xlsx.State // the versions it went through (see tell)
	saved     []int         // how many of them there were by the end of each of Steps
	session   *session
	filled    []string
	once      fault.Once
	report    string
	empty     bool
	// unmadeReport is why there is none: a file it compares could not be written.
	unmadeReport error
	left         []Offer
	wroteOnce    fault.Once
	wrote        xlsx.Marks
}

// StepError is a command that failed: nothing was changed.
type StepError struct {
	Step int
	Err  error
}

func (e *StepError) Error() string { return e.Err.Error() }
func (e *StepError) Unwrap() error { return e.Err }

// notHeld are the commands that mean nothing on a workbook in memory.
var notHeld = map[string]string{
	"undo":       "a workbook a program holds has no undo list: the program keeps the workbook as it was",
	"skill":      "it is not about a workbook",
	"completion": "it is not about a workbook",
	"update":     "it is not about a workbook",
	"version":    "it is not about a workbook",
}

// bookless are those that are given without the workbook, whatever they are run on.
var bookless = map[string]bool{"agent-docs": true, "functions": true, "help": true}

// RunHeld runs commands on st, a workbook called name (nil: one that does not
// exist yet), one after the other: all of them, or none.
func RunHeld(name string, st *xlsx.State, steps []HeldStep) (*HeldRun, error) {
	return runHeld(name, st, steps, nil)
}

// runHeld runs them without the rows of the workbook's file where it can (see
// xlsx.Batch.Thinly): the version they leave then says how its file is made, by the same
// commands on the file of the version before. Once one of them needed the file, they are
// all run again on it, whatever they said and did.
func runHeld(name string, st *xlsx.State, steps []HeldStep, led ledSteps) (*HeldRun, error) {
	// Each do command has its own clock, shared by all attempts at it.
	var timing []xlsx.BatchTime
	for _, step := range steps {
		if slices.Contains(step.Args, "do") {
			timing = make([]xlsx.BatchTime, len(steps))
			break
		}
	}
	retryFile := false
	if st.Rowless() && !Whole && !addsSheet(st, steps) {
		r, by, err := runOn(name, st, steps, led, runKind{thin: true, timing: timing})
		why := by.Why()
		// A typed version inherits the old layout. Saving can remove the
		// last rich string and let the disk editor work without the rows.
		if why == "" && by.Kept() == xlsx.ExtraText && !st.FromFile() &&
			(len(steps) == 1 && thinOnDisk(steps[0].Args) || spliced(steps)) {
			why = xlsx.ExtraText
		}
		retryFile = (why == xlsx.MaybeEmpty || why == xlsx.ExtraText) && len(steps) == 1 && thinOnDisk(steps[0].Args)
		if why == "" {
			if err == nil {
				r.tell()
			}
			return r, err
		}
		if WentWhole != nil {
			WentWhole(why)
		}
	}
	if st != nil && !Whole && len(steps) > 0 && (spliced(steps) || retryFile) {
		// On the command line only the lines that need the rows have them.
		if r, err := runSpliced(name, st, steps, led, false, timing); r != nil || err != nil {
			if err == nil {
				r.tell()
			}
			return r, err
		}
	}
	r, _, err := runOn(name, st, steps, led, runKind{timing: timing})
	return r, err
}

// runSpliced has the file made as the command line makes it that goes without the rows;
// nil where it needs them all the way.
func runSpliced(name string, before *xlsx.State, steps []HeldStep, led ledSteps, again bool, timing []xlsx.BatchTime) (*HeldRun, error) {
	on := before
	if !before.FromFile() { // the package it has in memory is spelled otherwise
		data, err := before.Data()
		if err != nil {
			return nil, err
		}
		on = xlsx.NewState(data).LateAs(before)
	}
	kind := runKind{thin: true, files: true, again: again, timing: timing}
	for {
		r, by, err := runOn(name, on, steps, led, kind)
		if by.Why() == "" {
			if r != nil {
				r.began(on, before)
			}
			return r, err
		}
		if kind.by = by; !by.Again() {
			return nil, nil
		}
	}
}

// addsSheet tells of one command that will need the whole file for sure, for it makes a sheet
// or takes one's name or rows: run without the rows first, it would do its work twice, a
// query's SQL too. What it does not see is found by the run itself.
func addsSheet(st *xlsx.State, steps []HeldStep) bool {
	if len(steps) != 1 || len(steps[0].Args) < 2 {
		return false
	}
	args := steps[0].Args
	switch args[0] {
	case "sheet":
		return slices.Contains([]string{"add", "copy", "rename", "delete"}, args[1])
	case "query":
		for i, a := range args {
			into, ok := strings.CutPrefix(a, "--into=")
			if a == "--into" && i+1 < len(args) {
				into, ok = args[i+1], true
			}
			if !ok {
				continue
			}
			wb, err := st.Cells()
			if err != nil {
				return false
			}
			r, err := grid.ParseRef(into, func(n string) bool { return wb.Sheet(n) != nil })
			return err == nil && r.Sheet != "" && wb.Sheet(r.Sheet) == nil
		}
	}
	return false
}

// Whole has every command run on the workbook's file, and WentWhole is told why one was:
// both are for tests, and for measuring.
var (
	Whole     bool
	WentWhole func(why string)
)

// tell says of each version the run went through how it is made of the one it began on:
// by the commands up to the one that left it, of which it is the same save. A script or a
// batch leaves several.
func (r *HeldRun) tell() {
	name, before := r.name, r.before
	more := work.Now() != nil && work.Now().More
	step, thinly := 0, spliced(r.Steps) || len(r.Steps) == 1 && thinOnDisk(r.Steps[0].Args)
	for i, s := range r.saves {
		last := s == r.saves[len(r.saves)-1] // it may be there twice
		for r.saved[step] <= i {
			step++
		}
		steps := r.Steps[: step+1 : step+1]
		remade := func(file bool) (*xlsx.State, error) {
			// The file is the one the command line gives, by the same way.
			thin := !file || last && thinly
			var again *HeldRun
			var err error
			if file && thin {
				again, err = runSpliced(name, before, steps, nil, true, nil)
			} else {
				var by *xlsx.Thin
				if again, by, err = runOn(name, before, steps, nil, runKind{thin: thin, again: true}); by.Why() != "" {
					again, err = nil, nil
				}
			}
			if again == nil && err == nil {
				again, _, err = runOn(name, before, steps, nil, runKind{again: true})
			}
			switch {
			case err != nil:
				return nil, err
			case i >= len(again.saves):
				return nil, errors.New("the commands leave another version when they are made again")
			case last || i == len(again.saves)-1:
				return again.After, nil // which the guard may have put right
			}
			return again.saves[i], nil
		}
		s.Again(func(file bool) (st *xlsx.State, err error) {
			// Its results had all the time they needed, or it would not be made again: it is not
			// held to any now, and what was left out before is left out again.
			w := work.Now().With(24 * time.Hour)
			w.More = more
			work.In(w, func() { st, err = remade(file) })
			return st, err
		})
	}
	r.saves = nil
}

// spliced tells whether the steps are, on the command line, a batch that goes without the
// rows and is written once.
func spliced(steps []HeldStep) bool {
	if len(steps) == 1 {
		_, ok := thinBatch(steps[0].Args, steps[0].script)
		return ok
	}
	lines := make([][]string, len(steps))
	for i, s := range steps {
		lines[i] = s.Args
	}
	return thinLines(lines)
}

// began has the run say it began on before, which on is the file of.
func (r *HeldRun) began(on, before *xlsx.State) {
	r.before = before
	if r.After == on {
		r.After = before
	}
	for i, s := range r.Starts {
		if s == on {
			r.Starts[i] = before
		}
	}
}

// RunLed makes the commands of a run again on another version of its workbook.
// lead gives what leads the i-th there, once those before it have gone as in went,
// up to where upto says of each.
func (was *HeldRun) RunLed(st *xlsx.State, steps []HeldStep, lead func(i int, went []xlsx.Went, upto []int) Lead) (*HeldRun, error) {
	return runHeld(was.name, st, steps, func(r *HeldRun, i int, upto []int, now *xlsx.State) ([]HeldStep, error) {
		wb, err := was.Starts[i].Grid()
		if err != nil {
			return nil, err
		}
		there, err := now.Grid()
		if err != nil {
			return nil, err
		}
		return leadStep(steps[i], leader{Lead: lead(i, r.Went, upto), was: wb, now: there, by: &beside{heads: map[lineOf]int{}}, took: was.tookIn(i)})
	})
}

// ledSteps gives the commands to run in place of the i-th.
type ledSteps func(r *HeldRun, i int, upto []int, now *xlsx.State) ([]HeldStep, error)

// script is a file the step was given, or for "" what stands on its input.
func (s HeldStep) script(name string) ([]byte, error) {
	if name == "" {
		return s.Input, nil
	}
	if b, ok := s.Files[name]; ok {
		return b, nil
	}
	return nil, fs.ErrNotExist
}

// runKind is how a run is made: without the rows of the file (see xlsx.Batch.Thinly), and
// for a version there is already, which nobody waits on or works on ahead for; files, where
// that is for its file (see xlsx.Batch.WithFiles). by is what the run before this one gave,
// where a line of it needed the rows (see xlsx.Thin.Again).
type runKind struct {
	timing             []xlsx.BatchTime
	thin, again, files bool
	by                 *xlsx.Thin
}

func runOn(name string, st *xlsx.State, steps []HeldStep, led ledSteps, kind runKind) (run *HeldRun, by *xlsx.Thin, err error) {
	if _, err := book.FormatOf(name); err != nil {
		return nil, nil, err
	}
	r := &HeldRun{name: name, before: st, After: st}
	r.dir = memoryDir()
	r.path = r.dir + name
	stopped := !kind.again && st.Begin()
	defer func() {
		if err != nil && stopped {
			st.Warming(nil)
		}
	}()
	b := xlsx.Hold(r.path, st)
	defer b.End()
	if kind.thin {
		by = b.Thinly(kind.by)
		if spliced(steps) || kind.again && !kind.files {
			// A version made again is made as it was: without the rows, not of typed cells, which
			// one run can find and the next not, by what is worked out by then.
			b.AsBatch()
		}
		if kind.files {
			b.WithFiles(len(steps) != 1 || !thinOnDisk(steps[0].Args))
		}
	}
	defer fault.Caught(&err)
	r.session = newSession(r.path)
	r.session.held, r.session.started = true, true
	var upto []int // of Went, by the end of each of steps
	for i, step := range steps {
		as := []HeldStep{step}
		if led != nil {
			err := func() (err error) {
				defer fault.Caught(&err)
				as, err = led(r, i, upto, b.State())
				return err
			}()
			if err != nil {
				return nil, by, &StepError{i, err}
			}
		}
		for _, step := range as {
			r.Steps, r.Starts = append(r.Steps, step), append(r.Starts, b.State())
			if kind.files && len(step.Args) > 0 && step.Args[0] != "do" {
				if err := b.Line(step.Args, needsRows(step.Args)); err != nil {
					return nil, by, err
				}
			}
			files := &folder{dir: r.dir, name: r.name, given: step.Files, made: map[string][]byte{}, ways: maps.Clone(step.Ways)}
			if files.ways == nil {
				files.ways = map[string]any{}
			}
			var timing *xlsx.BatchTime
			if kind.timing != nil {
				timing = &kind.timing[i]
			}
			out, offers, filled, err := runHeldSafely(r, step, files, timing)
			r.filled = append(r.filled, filled...)
			if by.Why() != "" {
				return nil, by, errNeedsRows // it is run again
			}
			failed := err == errSilent
			if err != nil && !failed {
				return nil, by, &StepError{i, r.unnamed(err)}
			}
			r.Said, r.Failed = append(r.Said, r.clean(out)), append(r.Failed, failed)
			r.Made, r.Ways, r.Upto = append(r.Made, files.made), append(r.Ways, files.ways), append(r.Upto, len(r.Went))
			r.tookBy, r.saved = append(r.tookBy, len(r.session.took)), append(r.saved, len(b.Saves()))
			r.Offers = append(r.Offers, r.offered(offers))
		}
		upto = append(upto, len(r.Went))
	}
	if kind.files && kind.thin && by.Why() == "" {
		if err := b.Settle(); err != nil {
			return nil, by, err
		}
	}
	saved := b.Changed()
	b.DiscardEmpty(&r.session.written)
	r.saves = b.Saves()
	if !b.Changed() && (saved || r.empty) {
		// This belongs to the command's answer. There is no new version,
		// hence no change report for the caller to request later.
		r.session.after, r.session.tried = nil, nil
		if len(r.Said) == 1 {
			text := r.Said[0]
			if json.Valid(text) {
				if out, err := marshalPlain(withChange(json.RawMessage(text), &changeReport{Unchanged: true})); err == nil {
					r.Said[0] = append(out, '\n')
				}
			} else {
				r.Said[0] = append(text, noChangeLine...)
			}
		}
	}
	if b.Changed() {
		r.After = b.State()
		if err := r.guard(); err != nil {
			return nil, by, &StepError{len(steps) - 1, r.unnamed(err)}
		}
	}
	if kind.again {
		return r, by, nil
	}
	r.After.Follow(r.before)
	if r.After != r.before || stopped {
		var made []*xlsx.State
		for _, s := range r.Starts {
			if s != r.before && s != r.After && !slices.Contains(made, s) {
				made = append(made, s)
			}
		}
		if kind, _ := book.FormatOf(name); kind == "xlsx" {
			r.After.Warming(made)
		}
	}
	return r, by, nil
}

// guard keeps from the program what Excel would refuse, as every save does.
// What was not written yet passed it as it was typed (see xlsx.State).
func (r *HeldRun) guard() error {
	if kind, _ := book.FormatOf(r.name); kind != "xlsx" || !r.After.Written() {
		return nil
	}
	after, note, err := xlsx.Guarded(r.before, r.After)
	if err != nil {
		return err
	}
	r.After, r.Note = after, note
	return nil
}

// runHeldSafely is runHeldStep, whose panic is the command's error: the workbook stays
// as it was before the run, as it does after any other.
func runHeldSafely(r *HeldRun, step HeldStep, files *folder, timing *xlsx.BatchTime) (out []byte, offers []toFinish, filled []string, err error) {
	defer func() {
		if fault.Is(err) && len(step.Args) > 0 {
			err = fmt.Errorf("%s: %w", step.Args[0], err)
		}
	}()
	defer fault.Caught(&err)
	fault.At("a command")
	return runHeldStep(r, step, files, timing)
}

func runHeldStep(r *HeldRun, step HeldStep, files *folder, timing *xlsx.BatchTime) ([]byte, []toFinish, []string, error) {
	var out bytes.Buffer
	data := &heard{r: bytes.NewReader(step.Input)}
	a := &app{stdin: data, stdout: &out, stderr: &out, batch: true, held: true, batchTime: timing, session: r.session, files: files}
	root := a.root()
	a.json = step.JSON // root() bound the flag, at its default
	if len(step.Args) == 0 {
		return nil, nil, nil, errors.New("no command")
	}
	cmd, rest, err := root.Find(step.Args)
	if err != nil || cmd == root {
		return nil, nil, nil, fmt.Errorf("unknown command %q. Choose one of %s", step.Args[0], commandChoices(root, notHeld))
	}
	top := cmd
	for top.Parent() != root {
		top = top.Parent()
	}
	if why, ok := notHeld[top.Name()]; ok {
		return nil, nil, nil, fmt.Errorf("%s: %s", top.Name(), why)
	}
	if cmd.HasSubCommands() {
		return nil, nil, nil, fmt.Errorf("%s needs one of: %s", cmd.Name(), subNames(cmd))
	}
	args := strings.Fields(cmd.CommandPath())[1:] // flags may stand before it
	if !bookless[top.Name()] {
		args = append(args, r.path)
		if len(rest) > 0 && top.Name() != "do" && top.Name() != "convert" && top.Name() != "diff" && isWorkbookPath(rest[0]) {
			if !sameFile(rest[0], r.name) {
				return nil, nil, nil, fmt.Errorf("the workbook held is %s; this command names %s", r.name, rest[0])
			}
			rest = rest[1:] // the file, written out of habit
		}
	}
	if _, ok := files.given[r.name]; ok {
		return nil, nil, nil, fmt.Errorf("%s is the workbook held; give the other file another name", r.name)
	}
	defer files.hold()()
	root.SetIn(data)
	root.SetOut(&out)
	root.SetErr(&out)
	// A dry run's moves belong to its preview alone. Conversely do and
	// script can already have discarded an identical save by this point.
	start := len(r.session.went)
	err = execute(root, append(args, rest...))
	if !a.dryRun {
		r.Went = append(r.Went, r.session.went[start:]...)
	}
	if a.unchanged {
		r.empty = true
	}
	if !a.json {
		if top.Name() != "do" {
			a.printSkipped(a.skippedFormulas)
		}
		a.tell(err == nil || err == errSilent)
	}
	if (err == nil || err == errSilent) && !data.read && step.Input != nil {
		err = fmt.Errorf("%s did not read the input given with it", top.Name())
	}
	return out.Bytes(), a.offers, a.filled, err
}

// Report is the change report the command line prints after the commands, and
// what they left to finish; "" when nothing changed.
// Where it could not be made it says so, and err why: the change is made all the same.
func (r *HeldRun) Report() (report string, err error) {
	defer func() {
		if err != nil {
			report = "the report could not be made: " + err.Error() + "\n"
		}
	}()
	defer fault.Caught(&err)
	r.once.Do(func() {
		fault.At("a report")
		s, after := r.session, r.After
		if after == r.before { // a dry run may have something to say
			if after = s.tried; after == nil && s.after != nil {
				after = xlsx.NewState(s.after).LateAs(r.After)
			}
			if after == nil {
				return
			}
		}
		// What is known of the two versions is known to the report too.
		b := xlsx.Between(r.path, r.before, after)
		defer b.End()
		s.after, r.unmadeReport = after.Data()
		if r.unmadeReport == nil {
			if s.before, r.unmadeReport = r.before.Data(); errors.Is(r.unmadeReport, fs.ErrNotExist) {
				r.unmadeReport = nil
			}
		}
		if fault.Is(r.unmadeReport) {
			panic(r.unmadeReport) // of the moment, perhaps: who asks next has it made anew
		} else if r.unmadeReport != nil {
			return
		}
		var out bytes.Buffer
		a := &app{stdout: &out, stderr: &out, held: true, session: s, filled: r.filled}
		c := a.changeReport()
		a.printChange(c)
		a.printFinish(c)
		r.report = string(r.clean(out.Bytes()))
		if c != nil {
			r.left = r.offered(c.ToFinish)
		}
	})
	return r.report, r.unmadeReport
}

// Left is what the report says is to finish.
func (r *HeldRun) Left() ([]Offer, error) {
	_, err := r.Report()
	return r.left, err
}

// An Offer is something left to do, and the commands that do it.
type Offer struct {
	What  string
	Steps []HeldStep
}

// offered reads the commands suggested as they are printed: sheets cond FILE
// S!A2 --clear && ....
func (r *HeldRun) offered(some []toFinish) (out []Offer) {
	for _, f := range some {
		o := Offer{What: string(r.clean([]byte(f.What)))}
		ws, err := words.Texts(f.Command)
		if err != nil {
			continue
		}
		for len(ws) > 0 {
			end := slices.Index(ws, "&&")
			if end < 0 {
				end = len(ws)
			}
			var args []string
			for _, w := range ws[:end] {
				if w != r.path {
					args = append(args, w)
				}
			}
			if len(args) > 1 && args[0] == "sheets" {
				o.Steps = append(o.Steps, HeldStep{Args: args[1:]})
			}
			ws = ws[min(end+1, len(ws)):]
		}
		if len(o.Steps) > 0 {
			out = append(out, o)
		}
	}
	return out
}

// clean takes the path the workbook was held under off what was printed.
func (r *HeldRun) clean(b []byte) []byte {
	return bytes.ReplaceAll(b, []byte(r.dir), nil)
}

func (r *HeldRun) unnamed(err error) error {
	if s := string(r.clean([]byte(err.Error()))); s != err.Error() {
		return &cleanError{s, err}
	}
	return err
}

type cleanError struct {
	text string
	err  error
}

func (e *cleanError) Error() string { return e.text }
func (e *cleanError) Unwrap() error { return e.err }

// ParseSteps reads commands as `sheets do` does.
func ParseSteps(script string) ([]HeldStep, error) {
	steps, err := parseScript(script)
	if err != nil {
		return nil, err
	}
	out := make([]HeldStep, len(steps))
	for i, st := range steps {
		out[i] = HeldStep{Args: st.args, Input: st.input}
		if st.from != "" {
			return nil, fmt.Errorf("line %d: < %s: a program's script reads no files; give the data in it (<<END ... END)", st.line, st.from)
		}
	}
	return out, nil
}

// Wrote are the cells the commands wrote, where they stand now, those of a sheet of
// values among them.
func (r *HeldRun) Wrote() *xlsx.Marks {
	r.wroteOnce.Do(func() {
		r.wrote.Join(&r.session.written)
		if s := r.session; s.cells.Any() && len(s.order) > 0 {
			r.wrote.JoinSheet(strings.ToLower(s.order[0]), s.order[0], &s.cells) // the one there is
		}
	})
	return &r.wrote
}

// StepLine writes a step as a line of a script.
func StepLine(s HeldStep) string {
	words := make([]string, len(s.Args))
	for i, w := range s.Args {
		// A line break within quotes is written as the script has a line go on.
		words[i] = strings.ReplaceAll(shellQuote(w), "\n", "\\\n")
	}
	line := strings.Join(words, " ")
	if s.Input == nil {
		return line
	}
	end := "END"
	for strings.Contains("\n"+string(s.Input)+"\n", "\n"+end+"\n") {
		end += "_"
	}
	text := string(s.Input)
	if text != "" && !strings.HasSuffix(text, "\n") {
		text += "\n"
	}
	return line + " <<" + end + "\n" + text + end
}

// SettleHeld is the workbook with the results it lacks (see xlsx.State.Settled).
func SettleHeld(name string, st *xlsx.State) (after *xlsx.State, err error) {
	if kind, err := book.FormatOf(name); err != nil || kind != "xlsx" || st == nil {
		return st, err
	}
	defer fault.Caught(&err)
	if after, err = st.Settled(memoryDir() + name); err != nil || after == st {
		return after, err
	}
	r := &HeldRun{name: name, before: st, After: after}
	if err := r.guard(); err != nil {
		return nil, err
	}
	r.After.Follow(st)
	r.After.Warming(nil)
	return r.After, nil
}

// PivotSource gives a held workbook the very source check compares, and
// whether that source changed since the workbook was opened. A sheet can
// move or be renamed: find the original pivot by its part.
func PivotSource(first, now *grid.Workbook, p grid.Pivot) (sheet *grid.Sheet, cells grid.Range, changed bool, why string) {
	next, why := pivotInputs(now, p)
	if why != "" {
		return nil, cells, false, why
	}
	if len(next) != 1 || next[0].sheet == nil || p.Sources[0].Consolidation {
		return nil, cells, false, "the source is not one local range"
	}
	in := next[0]
	if first != nil {
		for _, s := range first.Sheets {
			for _, was := range s.Pivots {
				if strings.EqualFold(was.Part, p.Part) {
					old, problem := pivotInputs(first, was)
					if problem == "" && len(old) == 1 && old[0].sheet != nil {
						changed = pivotDataChanged(old[0], in)
					}
					return in.sheet, in.cells, changed, ""
				}
			}
		}
	}
	return in.sheet, in.cells, false, ""
}
