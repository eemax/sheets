package cli

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"sort"
	"strings"
	"time"

	"github.com/dop251/goja"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/work"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/evanw/esbuild/pkg/api"
	"github.com/spf13/cobra"
)

// sheets script runs JavaScript or TypeScript against a workbook through
// the Office Scripts API (ExcelScript), the way agents and people already
// script Excel. Reads return what the cells hold now, formula results
// computed by the sheets calculator; the file is saved once at the end, as
// one undo step, and not at all when the script fails.

type scriptResult struct {
	Unknown  int             `json:"unknown,omitempty"`
	File     string          `json:"file"`
	Console  []string        `json:"console,omitempty"`
	Result   json.RawMessage `json:"result,omitempty"`
	Cells    int             `json:"cells_written"`
	Saved    bool            `json:"saved"`
	DryRun   bool            `json:"dry_run,omitempty"`
	Done     []string        `json:"done,omitempty"` // what else it changed: rows, sheets, styling
	Formulas *formulaReport  `json:"formulas,omitempty"`
	Warnings []string        `json:"warnings,omitempty"`
	Notes    []string        `json:"notes,omitempty"` // styling that conditional formats paint over
}

func (a *app) scriptCmd() *cobra.Command {
	var (
		code    string
		args    []string
		timeout time.Duration
		leave   bool
	)
	cmd := &cobra.Command{
		Use:   "script <file> [script.ts|script.js]",
		Short: "Run an Office Script (TypeScript or JavaScript) against a workbook",
		Long: `Run a script against a workbook, in Office Scripts' API (ExcelScript), as
in Excel's Automate tab. The script comes from a file, from -e, or from
stdin. It defines main, which gets the workbook:

  sheets script book.xlsx -e '
    function main(workbook: ExcelScript.Workbook) {
      const ws = workbook.getWorksheet("Sales");
      const values = ws.getUsedRange().getValues();
      const total = values.slice(1).reduce((s, r) => s + (r[3] as number), 0);
      ws.getRange("F1").setValue("Total");
      ws.getRange("F2").setFormula("=SUM(D2:D" + values.length + ")");
      return total;
    }'

or it is plain code using the global workbook. Arguments from --arg go to
main after the workbook (JSON values, or text). What main returns is
printed as JSON; console.log prints too.

Reads include the script's changes. Unknowns return null and block saving
unless --leave-out-unknown. Dates read as serials (getTexts for display).
Use new Date(Date.UTC(2026,0,1)) to avoid shifting dates. Writes parse input: "=SUM(A1:A9)" is a formula, "2026-07-01" a date,
"12%" a percentage. In formulas, {r} stands for the row.

The file is saved once at the end; nothing is saved if
the script throws. Tables are Excel tables, or a sheet's table named after
its sheet; addRows appends to a table's end, filling its formula
columns, above its total row. Scripts run without file or network access,
for at most --timeout, including native edits.

  sheets script book.xlsx cleanup.ts
  sheets script book.xlsx report.ts --arg 2026 --arg '"West"'`,
		Args: cobra.RangeArgs(1, 2),
		RunE: func(cmd *cobra.Command, argv []string) error {
			file := argv[0]
			var src []byte
			var err error
			name := "script"
			switch {
			case code != "" && len(argv) == 2:
				return errors.New("give the script as a file or with -e, not both")
			case code != "":
				src = []byte(code)
			case len(argv) == 2:
				name = filepath.Base(argv[1])
				if src, err = a.readFile(argv[1]); err != nil {
					return err
				}
			default:
				if f, ok := a.stdin.(*os.File); ok && isTerminal(f) {
					return errors.New("no script: give a file, -e 'code', or pipe it on stdin")
				}
				if src, err = io.ReadAll(a.stdin); err != nil {
					return err
				}
			}
			js, err := compileScript(name, string(src))
			if err != nil {
				return err
			}
			if err := a.claimFor(cmd, argv); err != nil {
				return err
			}
			b, err := xlsx.StartBatch(file)
			if err != nil {
				return err
			}
			defer b.End()
			a.begins(file, b)
			// The outer change may span several commands. Count each
			// destination once within this script, even if a previous
			// command also wrote there.
			written := &a.session.written
			if written.Len() != 0 {
				written = new(xlsx.Marks)
				a.session.perScript = written
				defer func() { a.session.perScript = nil }()
			}
			s := newScriptSession(a, file)
			defer s.close()
			res := scriptResult{File: file, DryRun: a.dryRun}
			out, runErr := s.run(name, js, args, timeout)
			res.Console = s.console
			if runErr != nil {
				if !a.json {
					for _, l := range s.console {
						a.printf("%s\n", l)
					}
				}
				return fmt.Errorf("%w; nothing was saved", runErr)
			}
			res.Result = out
			res.Done = s.done
			if len(s.styled) > 0 {
				res.Done = append(res.Done, "styling on "+plural(len(s.styled), "range"))
			}
			res.Formulas, res.Warnings = s.report, s.warningList()
			res.Unknown = len(s.unknown)
			a.ended(b)
			if b.Changed() {
				res.Cells = written.Len()
			}
			res.Notes = a.stylingPaintedOver(b)
			if s.dependent && !leave {
				return fmt.Errorf("nothing was saved: %s, and what it wrote after that may hang on it; give it a value, or --leave-out-unknown to save all the same", s.readUnknown())
			}
			if !a.dryRun {
				if err := b.Commit(); err != nil {
					return err
				}
				res.Saved = b.Changed()
				a.offerUndo = file
			}
			if a.json {
				return a.printJSON(res)
			}
			a.printScript(res)
			return nil
		},
	}
	f := cmd.Flags()
	f.StringVarP(&code, "eval", "e", "", "the script itself")
	f.BoolVar(&leave, "leave-out-unknown", false, "save though the script read cells whose value is unknown, as null")
	f.StringArrayVar(&args, "arg", nil, "an argument for main, after the workbook: JSON or text (repeatable)")
	f.DurationVar(&timeout, "timeout", time.Minute, "stop the script after this long")
	return cmd
}

func (a *app) printScript(res scriptResult) {
	for _, l := range res.Console {
		a.printf("%s\n", l)
	}
	if len(res.Result) > 0 {
		a.printf("result: %s\n", res.Result)
	}
	what := strings.Join(res.Done, "; ")
	if res.Cells > 0 {
		what = strings.TrimSuffix(plural(res.Cells, "cell")+" written; "+what, "; ")
	} else if what == "" {
		what = "no cell values written"
	}
	switch {
	case a.dryRun:
		a.printf("dry run: %s, nothing was saved\n", what)
	case res.Saved:
		a.printf("saved %s: %s\n", res.File, what)
	default:
		a.printf("%s: no changes\n", res.File)
	}
	a.printFormulaReport(res.Formulas)
	a.printWarnings(res.Warnings)
	for _, n := range res.Notes {
		a.printf("note: %s\n", n)
	}
	if a.undoCommand() != "" {
		a.hint("sheets diff %s", fileArgument(res.File))
	}
}

// compileScript turns TypeScript (or JavaScript) into JavaScript the
// interpreter runs, keeping the script's line numbers through a source map.
func compileScript(name, src string) (string, error) {
	r := api.Transform(src, api.TransformOptions{
		Loader:     api.LoaderTS,
		Target:     api.ES2017,
		Format:     api.FormatCommonJS,
		Sourcemap:  api.SourceMapInline,
		Sourcefile: name,
	})
	if len(r.Errors) > 0 {
		var msgs []string
		for _, m := range r.Errors {
			at := ""
			if m.Location != nil {
				at = fmt.Sprintf("line %d: ", m.Location.Line)
			}
			msgs = append(msgs, at+m.Text)
		}
		return "", fmt.Errorf("%s: %s", name, strings.Join(msgs, "; "))
	}
	return string(r.Code), nil
}

// scriptSession is a script's hold on the workbook: an editor for its
// writes, and the workbook as saved for its reads. A read after writes
// saves them (into the batch's copy in memory) and reads the result, so
// formulas show what saving stores.
type scriptSession struct {
	asNull bool               // a value getter returned null
	plain  map[cellKey]string // the plain formulas read, as they were shown
	a      *app
	file   string
	vm     *goja.Runtime
	fault  *fault.Fault // of sheets' own, under a call of the script

	deletes *xlsx.RowDeletes // consecutive bottom-up deletions
	same    *xlsx.EntryCheck // while only retyping existing constants
	ed      book.Editor      // open while there are writes to save
	wb      *grid.Workbook   // what reads see; nil when writes came since
	sheets  map[string]*sheetRef

	kept      keptTexts // texts among numbers
	console   []string
	done      []string
	written   []cellRef // formulas written, for the report
	report    *formulaReport
	warnings  []string
	unknown   map[string]bool              // cells read whose value is unknown
	spills    map[*grid.Sheet][]grid.Range // possible spills in the current state
	readSpill bool                         // a cell read could be filled by an unknown dynamic array
	dependent bool                         // the script asked for an edit after an unknown value
	read      map[string]string            // texts read that are something else where typed, by a cell; "" once told
	retyped   unlike                       // those that were typed
	recent    map[cellKey]bool             // formulas the open editor wrote
	styled    map[string]bool              // ranges styled
	active    *sheetRef                    // the sheet activated, if one was
}

// sheetRef names a sheet for the objects standing for it, through renames.
type sheetRef struct{ name string }

func newScriptSession(a *app, file string) *scriptSession {
	return &scriptSession{kept: keptTexts{}, a: a, file: file, sheets: map[string]*sheetRef{}, unknown: map[string]bool{}, read: map[string]string{}, recent: map[cellKey]bool{}, styled: map[string]bool{}}
}

func (s *scriptSession) close() {
	if s.ed != nil {
		s.ed.Close()
		s.ed = nil
	}
}

// fail ends the script with an error it can catch.
func (s *scriptSession) fail(format string, args ...any) {
	panic(s.vm.NewGoError(fmt.Errorf(format, args...)))
}

// must fails the script on an error.
func (s *scriptSession) must(err error) {
	if err != nil {
		// A script can catch a refusal and base its next change on it.
		var missing *grid.UnknownCells
		if errors.As(err, &missing) {
			for _, cell := range missing.Cells {
				s.unknown[grid.QuoteSheet(missing.Sheet)+"!"+cell] = true
			}
		}
		if f := faultOf(err); f != nil {
			// The script gets words of ours, for it may print them; who ran it is told of the fault.
			s.fault = f
			panic(s.vm.NewGoError(errors.New(faultSaid)))
		}
		panic(s.vm.NewGoError(xlsx.EntryError(s.file, err)))
	}
}

// editor is the editor for writes, opened on the first.
func (s *scriptSession) editor() book.Editor {
	ed := s.forValues()
	s.same = nil
	return ed
}

// deleteRows can defer moving the cells until just before the next read,
// another kind of edit or the end of the script.
func (s *scriptSession) deleteRows(sheet string, from, to int) {
	if s.ed == nil {
		s.deletes = xlsx.DeletingRows(s.editor(), sheet)
	}
	if !s.deletes.Add(sheet, from, to) {
		s.must(s.editor().DeleteRows(sheet, from, to))
	}
}

func (s *scriptSession) applyDeletes() error {
	d := s.deletes
	s.deletes = nil
	return d.Apply()
}

// Only setValue and setValues can keep the proof across calls. Any
// other edit, even one without a single cell written, goes through editor.
func (s *scriptSession) forValues() book.Editor {
	s.must(s.applyDeletes())
	if s.ed == nil {
		ed, err := book.Edit(s.file, true)
		s.must(err)
		s.ed = ed
		s.same = nil
		if !ed.Created() {
			s.same = new(xlsx.EntryCheck)
		}
	}
	// All mutations, including ones which write no cells, come here.
	// A later read may flush this editor but cannot make the change safe.
	s.dependent = s.dependent || len(s.unknown) != 0
	s.wb = nil
	return s.ed
}

// rangeEditor is an editor for a range operation (clear, copy, move,
// sort), which reads the workbook as the editor opened it: the writes
// before it are saved first.
func (s *scriptSession) rangeEditor() book.Editor {
	s.must(s.flush())
	return s.editor()
}

// rangeEditor flushed every earlier write; this editor alone has
// nothing to save. A later call will open another.
func (s *scriptSession) emptyRange() {
	s.warnings = append(s.warnings, s.ed.Warnings()...)
	s.ed.Close()
	s.ed = nil
}

// flush saves the writes so far into the batch.
func (s *scriptSession) flush() error {
	if err := s.applyDeletes(); err != nil {
		return err
	}
	if s.ed == nil {
		return nil
	}
	ed := s.ed
	s.ed = nil
	defer ed.Close()
	if s.same != nil {
		s.warnings = append(s.warnings, ed.Warnings()...)
		return nil
	}
	if err := ed.Save(false); err != nil {
		return err
	}
	s.a.track(s.file, ed)
	s.warnings = append(s.warnings, ed.Warnings()...)
	s.wb = nil
	s.recent = map[cellKey]bool{}
	return nil
}

// state is the workbook as reads see it: the file as last saved.
func (s *scriptSession) state() *grid.Workbook {
	if s.wb != nil {
		return s.wb
	}
	s.must(s.flush())
	wb, err := s.a.open(s.file)
	if errors.Is(err, os.ErrNotExist) {
		// A new file: make it, with its first sheet.
		s.editor()
		s.must(s.flush())
		wb, err = s.a.open(s.file)
	}
	s.must(err)
	wb.OnUnknown = func(sheet string, row, col int) {
		s.unknown[cellAt(sheet, row, col)] = true
	}
	s.spills = nil
	s.wb = wb
	return wb
}

// possibleSpill asks whether an unknown dynamic array could reach a
// cell, or any part of a range ending there. It can only grow down and
// right. The file may give the anchor alone, with no result cells yet.
func (s *scriptSession) possibleSpill(sh *grid.Sheet, row, col int) bool {
	start, ok := s.spillReaching(sh, row, col)
	if ok {
		s.readSpill = true
		s.unknown[cellAt(sh.Name, start.R1, start.C1)] = true
	}
	return ok
}

func (s *scriptSession) spillReaching(sh *grid.Sheet, row, col int) (grid.Range, bool) {
	if len(sh.Spills) == 0 {
		return grid.Range{}, false
	}
	starts, ok := s.spills[sh]
	if !ok {
		starts = s.spillStarts(sh)
		if s.spills == nil {
			s.spills = make(map[*grid.Sheet][]grid.Range)
		}
		s.spills[sh] = starts
	}
	i := sort.Search(len(starts), func(i int) bool { return starts[i].C1 <= col })
	if i == len(starts) || starts[i].R1 > row {
		return grid.Range{}, false
	}
	return starts[i], true
}

// Spills stand in row order. Keep just those that reach farther left
// than any before, so reading a range does not check every spill per
// cell. Building the index isn't a read by the script.
func (s *scriptSession) spillStarts(sh *grid.Sheet) []grid.Range {
	wb := s.state()
	observe := wb.OnUnknown
	wb.OnUnknown = nil
	defer func() { wb.OnUnknown = observe }()
	var starts []grid.Range
	for _, a := range sh.Spills {
		if len(starts) != 0 && starts[len(starts)-1].C1 <= a.C1 {
			continue
		}
		if c := wb.Value(sh, a.R1, a.C1); c != nil && c.Pending {
			starts = append(starts, a)
		}
	}
	return starts
}

// cellValue gives the same unknown as for a missing formula result
// where a spill may appear. A value typed there would block the spill.
func (s *scriptSession) cellValue(sh *grid.Sheet, row, col int) *grid.Cell {
	c := s.state().Value(sh, row, col)
	if len(sh.Spills) == 0 || c != nil && c.Formula != "" {
		return c
	}
	if c != nil && !c.IsEmpty() {
		a, ok := sh.SpillAt(row, col)
		if !ok || !sh.Get(a.R1, a.C1).Pending {
			return c
		}
	}
	if s.possibleSpill(sh, row, col) {
		return &grid.Cell{Pending: true}
	}
	return c
}

// A copy, sort or filter reads in the editor, not through cellValue.
// Check its source for an apparent blank the editor cannot see yet.
func (s *scriptSession) spillSource(sh *grid.Sheet, area grid.Range) {
	for row := area.R2; row >= area.R1; row-- {
		if _, ok := s.spillReaching(sh, row, area.C2); !ok {
			return
		}
		if row&255 == 0 {
			work.Poll()
		}
		for col := area.C2; col >= area.C1; col-- {
			if c := sh.At(row, col); c == nil || c.IsEmpty() {
				if s.possibleSpill(sh, row, col) {
					return
				}
				break // no blank farther left in this row can be reached
			}
		}
	}
}

// sheet finds a sheet as it is now.
func (s *scriptSession) sheet(ref *sheetRef) *grid.Sheet {
	sh := s.state().Sheet(ref.name)
	if sh == nil {
		s.fail("the worksheet %q no longer exists", ref.name)
	}
	return sh
}

// ref is the one sheetRef of a sheet.
func (s *scriptSession) ref(name string) *sheetRef {
	k := strings.ToLower(name)
	if r, ok := s.sheets[k]; ok {
		return r
	}
	r := &sheetRef{name: name}
	s.sheets[k] = r
	return r
}

func (s *scriptSession) renamed(from, to string) {
	r := s.ref(from)
	delete(s.sheets, strings.ToLower(from))
	r.name = to
	s.sheets[strings.ToLower(to)] = r
}

func scriptTimeoutError(timeout time.Duration) error {
	return fmt.Errorf("script stopped: the script ran longer than %s (--timeout)", timeout)
}

// Interrupt stops JavaScript and End reaches workbook calls and their
// workers. Some built-ins, such as a backtracking regexp, see neither.
// Give the normal error path a moment to unwind, then have the standalone
// command exit. A program holding a workbook must wait for the call.
func (a *app) scriptTimer(timeout time.Duration, end func()) func() {
	if a.scriptTimeout == nil {
		timer := time.AfterFunc(timeout, end)
		return func() { timer.Stop() }
	}
	finished, done := make(chan struct{}), make(chan struct{})
	timer := time.AfterFunc(timeout, func() {
		defer close(done)
		end()
		select {
		case <-finished:
		case <-time.After(20 * time.Millisecond):
			a.scriptTimeout(func() {
				a.printError(fmt.Errorf("%w; nothing was saved", scriptTimeoutError(timeout)))
			})
		}
	})
	// Disarm or join the timer before the batch can reach the disk.
	return func() {
		if !timer.Stop() {
			close(finished)
			<-done
		}
	}
}

// run gives JavaScript, native workbook calls and the final in-memory
// save the same deadline.
func (s *scriptSession) run(name, js string, args []string, timeout time.Duration) (out json.RawMessage, err error) {
	run := func() {
		out, err = s.execute(name, js, args)
		work.Poll()
		if err == nil {
			err = s.finish()
		}
	}
	if timeout <= 0 {
		run()
		return
	}
	w := work.Child()
	defer context.AfterFunc(work.Context(), w.End)()
	start := time.Now()
	defer s.a.scriptTimer(timeout, w.End)()
	defer func() {
		p := recover()
		if p != nil {
			if _, interrupted := p.(*goja.InterruptedError); !interrupted && !fault.Ended(fault.Of(p)) {
				panic(p)
			}
		}
		work.Poll() // the parent's cancellation is not a script timeout
		if time.Since(start) >= timeout {
			out, err = nil, scriptTimeoutError(timeout)
		} else if p != nil {
			panic(p)
		}
	}()
	w.Run(run)
	return
}

func (s *scriptSession) execute(name, js string, args []string) (json.RawMessage, error) {
	vm := goja.New()
	s.vm = vm
	vm.SetFieldNameMapper(goja.UncapFieldNameMapper())
	module := vm.NewObject()
	exports := vm.NewObject()
	module.Set("exports", exports)
	vm.Set("module", module)
	vm.Set("exports", exports)
	vm.Set("workbook", &jsWorkbook{s})
	vm.Set("__log", func(line string) { s.console = append(s.console, line) })
	if _, err := vm.RunString(scriptPrelude); err != nil {
		return nil, fmt.Errorf("internal error in the script runtime: %v", err)
	}
	// Where a program ends it, no line of the script runs any more.
	defer context.AfterFunc(work.Context(), func() { vm.Interrupt(work.Ended{}.String()) })()
	if _, err := vm.RunScript(name, js); err != nil {
		work.Poll()
		return nil, s.scriptError(err)
	}
	main := vm.Get("main")
	if main == nil || goja.IsUndefined(main) {
		main = exports.Get("main")
	}
	fn, ok := goja.AssertFunction(main)
	if !ok {
		if len(args) > 0 {
			return nil, errors.New("--arg goes to the script's main, and it defines none (function main(workbook, arg) { ... })")
		}
		return nil, nil // plain code, run already
	}
	params := []goja.Value{vm.Get("workbook")}
	for _, a := range args {
		var v any
		if err := json.Unmarshal([]byte(a), &v); err != nil {
			v = a
		}
		params = append(params, vm.ToValue(v))
	}
	out, err := fn(goja.Undefined(), params...)
	if err != nil {
		return nil, s.scriptError(err)
	}
	if out != nil && out.ExportType() == reflect.TypeFor[*goja.Promise]() {
		p := out.Export().(*goja.Promise)
		// An async main: its jobs have run with the call.
		switch p.State() {
		case goja.PromiseStateRejected:
			if s.fault != nil {
				return nil, s.scriptError(nil)
			}
			return nil, fmt.Errorf("script error: %s", thrown(p.Result()))
		case goja.PromiseStatePending:
			return nil, errors.New("script error: main's promise never settled")
		}
		out = p.Result()
	}
	if out == nil || goja.IsUndefined(out) {
		return nil, nil
	}
	text, err := vm.RunString("(function(v){ return JSON.stringify(v); })")
	if err != nil {
		return nil, err
	}
	stringify, _ := goja.AssertFunction(text)
	j, err := stringify(goja.Undefined(), out)
	work.Poll()
	if err != nil || goja.IsUndefined(j) {
		return json.RawMessage(fmt.Sprintf("%q", out.String())), nil
	}
	return json.RawMessage(j.String()), nil
}

// thrown describes a thrown value: an error's name and message.
func thrown(v goja.Value) string {
	if v == nil {
		return "undefined"
	}
	msg := v.String()
	if o, ok := v.(*goja.Object); ok {
		if m := o.Get("message"); m != nil && !goja.IsUndefined(m) {
			if n := o.Get("name"); n != nil && !goja.IsUndefined(n) && n.String() != "GoError" && n.String() != "Error" {
				msg = n.String() + ": " + m.String()
			} else {
				msg = m.String()
			}
		}
	}
	return msg
}

// scriptError reports what the script threw, with the line; where sheets itself went wrong
// under it, that, whatever the script made of it.
func (s *scriptSession) scriptError(err error) error {
	if s.fault != nil {
		return fmt.Errorf("script: %w", s.fault)
	}
	var ex *goja.Exception
	if errors.As(err, &ex) {
		msg := thrown(ex.Value())
		if at := firstFrame(ex.String()); at != "" {
			msg += " (" + at + ")"
		}
		return fmt.Errorf("script error: %s", msg)
	}
	var in *goja.InterruptedError
	if errors.As(err, &in) {
		return fmt.Errorf("script stopped: %v", in.Value())
	}
	return fmt.Errorf("script error: %v", err)
}

// firstFrame picks the script's own place out of a stack trace: "at
// main (report.ts:4:9(18))" gives report.ts line 4.
func firstFrame(stack string) string {
	for _, l := range strings.Split(stack, "\n") {
		if m := framePlace.FindStringSubmatch(l); m != nil && !strings.Contains(l, "native") {
			return m[1] + " line " + m[2]
		}
	}
	return ""
}

var framePlace = regexp.MustCompile(`at .*?\(?([^\s()]+):(\d+):\d+`)

// finish saves the script's last writes and reports its formulas: their
// results as saved, and for those written since the last read, why the
// calculator left one out.
func (s *scriptSession) finish() error {
	if err := s.applyDeletes(); err != nil {
		return err
	}
	last := s.ed
	was := &grid.Workbook{}
	if last != nil {
		was = last.Workbook()
	}
	s.warnings = append(s.warnings, s.kept.say(was)...)
	if last != nil {
		s.ed = nil
		defer last.Close()
		if s.same == nil {
			if err := last.Save(false); err != nil {
				return err
			}
			s.a.track(s.file, last)
		}
		s.warnings = append(s.warnings, last.Warnings()...)
		s.wb = nil
	}
	if len(s.written) == 0 {
		return nil
	}
	wb, err := book.Open(s.file)
	if err != nil {
		return err
	}
	// The formulas still where they were written: not moved or deleted.
	var still []cellRef
	seen := map[cellKey]bool{}
	for _, c := range s.written {
		k := cellKey{strings.ToLower(c.sheet), c.row, c.col}
		if sh := wb.Sheet(c.sheet); sh != nil && !seen[k] && sh.Get(c.row, c.col).Formula != "" {
			seen[k] = true
			still = append(still, c)
		}
	}
	s.report = evaluateFormulas(&savedState{wb: wb, last: last, recent: s.recent}, still, true)
	return nil
}

// savedState evaluates cells from the workbook as saved.
type savedState struct {
	wb     *grid.Workbook
	last   book.Editor      // the editor of the last writes
	recent map[cellKey]bool // the cells it wrote
}

func (st *savedState) Evaluate(sheet string, row, col int) (grid.Cell, string, bool) {
	if st.last != nil && st.recent[cellKey{strings.ToLower(sheet), row, col}] {
		return st.last.Evaluate(sheet, row, col)
	}
	sh := st.wb.Sheet(sheet)
	if sh == nil {
		return grid.Cell{}, "no such sheet", false
	}
	c := st.wb.Value(sh, row, col)
	switch {
	case c == nil:
		return grid.Cell{}, "", true
	case c.Pending:
		return grid.Cell{}, "the sheets calculator cannot compute it; Excel computes it on open", false
	}
	return grid.Cell{Kind: c.Kind, Num: c.Num, Text: c.Text, Bool: c.Bool}, "", true
}

func (st *savedState) SheetList() []string { return st.wb.SheetNames() }

type cellKey struct {
	sheet    string
	row, col int
}

// warningList gives the warnings once each, in order.
func (s *scriptSession) warningList() []string {
	var out []string
	seen := map[string]bool{}
	for _, w := range s.warnings {
		if !seen[w] {
			seen[w] = true
			out = append(out, w)
		}
	}
	if len(s.unknown) > 0 {
		out = append(out, s.readUnknown())
	}
	if t := s.retyped.said("where a script sets it, as in Excel"); t != "" {
		out = append(out, strings.Replace(t, ", or --raw,", "", 1))
	}
	return out
}

// readUnknown names the cells read that have no value sheets knows.
func (s *scriptSession) readUnknown() string {
	var cells []string
	for c := range s.unknown {
		cells = append(cells, c)
	}
	sortCells(cells)
	if s.readSpill {
		return fmt.Sprintf("the script encountered %s with unknown values, including a dynamic array that may spill into the cells read: %s", plural(len(cells), "cell"), listCells(cells, 5))
	}
	if !s.asNull {
		return fmt.Sprintf("the script encountered %s with unknown values: %s", plural(len(cells), "cell"), listCells(cells, 5))
	}
	return fmt.Sprintf("the script read %s whose formula result the sheets calculator cannot compute, as null: %s", plural(len(cells), "cell"), listCells(cells, 5))
}

// scriptPrelude defines console and the ExcelScript enums.
const scriptPrelude = `
var console = (function () {
  function show(v) {
    if (typeof v === "string") return v;
    if (v === undefined) return "undefined";
    if (typeof v === "function") return "[function]";
    try { var j = JSON.stringify(v); return j === undefined ? String(v) : j; } catch (e) { return String(v); }
  }
  function log() { __log(Array.prototype.map.call(arguments, show).join(" ")); }
  return { log: log, info: log, warn: log, error: log, debug: log };
})();
// Every ExcelScript enum: a member's value is its name capitalized, as in
// Office Scripts (ExcelScript.BorderIndex.edgeBottom is "EdgeBottom").
var ExcelScript = (function () {
  function member(t, k) {
    if (typeof k !== "string") return t[k];
    return k.charAt(0).toUpperCase() + k.slice(1);
  }
  var enums = {};
  return new Proxy(enums, {
    get: function (t, k) {
      if (typeof k !== "string") return t[k];
      if (!(k in t)) t[k] = new Proxy({}, { get: member });
      return t[k];
    },
  });
})();
`
