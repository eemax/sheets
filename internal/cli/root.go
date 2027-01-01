// Package cli implements the sheets commands.
package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"runtime/debug"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/analyze"
	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/fault"
	"github.com/eemax/sheets/internal/grid"
	"github.com/eemax/sheets/internal/input"
	"github.com/eemax/sheets/internal/undo"
	"github.com/eemax/sheets/internal/update"
	"github.com/eemax/sheets/internal/words"
	"github.com/eemax/sheets/internal/xlsx"
	"github.com/spf13/cobra"
	"github.com/spf13/pflag"
)

// Version is set at build time with -ldflags "-X ...cli.Version=v1.2.3".
var Version = ""

// errSilent ends a command with exit status 1 after it has printed its own
// message (fmt --check).
var errSilent = errors.New("")

type app struct {
	args            []string // as given, for the report of a fault
	skippedFormulas int      // reported once per batch
	stdin           io.Reader
	stdout          io.Writer
	stderr          io.Writer
	json            bool
	tty             bool
	dryRun          bool
	// Only the standalone process can end a script that ignores interrupts.
	scriptTimeout func(report func())
	// batch is set for the commands of a batch (sheets do): they print no
	// next-step hints, and no change report (the batch prints one).
	batch     bool
	runEd     *editRun
	batchTime *xlsx.BatchTime
	afterSave func() error // report a line’s formula results after a shared save
	// held is set for the commands of a program on a workbook it holds.
	held bool
	// files are those a held command names; nil: they are on the disk.
	files *folder
	// claims are the files the command may change (see claim.go); nil: none is on the disk.
	claims *claims
	// A thin run commits after the command. Keep its JSON until the journal
	// has answered too. Lines of a batch have no journal of their own.
	thin        bool
	pendingJSON any
	offerUndo   string // name as given, for commands that suggest how to take a change back
	// dull are the stretches of stdout, a batch's step, that a quiet batch leaves out: what
	// say printed as nothing to look at.
	dull [][2]int
	// session follows what the command's edits did, for the change report
	// (see change.go); changed is the report, once worked out.
	session   *session
	changed   *changeReport
	unchanged bool // the command itself established that no edit was needed
	// hints wait for the change report, which comes before them.
	hints  []string
	damage []string // incomplete reads, also on the JSON result
	told   []string // doubts and faults in the files read
	// offers are commands that the answer suggests, which run as they stand.
	offers []toFinish
	// leaves are the totals and later blocks not taken with their table.
	leaves []string
	// filled are the columns each write said it filled in new rows.
	filled []string
}

// Main runs the CLI and returns the process exit code.
func Main(args []string, stdin io.Reader, stdout, stderr io.Writer) int {
	return runMain(args, stdin, stdout, stderr, nil)
}

// Process runs the standalone command. On a script that won't stop,
// scriptTimeout prints the error with report and exits the process.
func Process(scriptTimeout func(report func())) int {
	args := os.Args[1:]
	if slices.Equal(args, []string{"update", "--look"}) { // what a command left to be done (update.Start)
		if _, ok := released(); ok {
			update.Look()
		}
		return 0
	}
	started := lookBeside(args)
	code := runMain(args, os.Stdin, os.Stdout, os.Stderr, scriptTimeout)
	started()
	afterwards(args, code, os.Stderr)
	return code
}

func runMain(args []string, stdin io.Reader, stdout, stderr io.Writer, scriptTimeout func(report func())) (code int) {
	// Keep the previous version of every file sheets overwrites.
	command := "sheets " + strings.Join(args, " ")
	cs := &claims{}
	defer cs.release()
	defer func() {
		if f := fault.Of(recover()); f != nil {
			err := fault.Told(f)
			var saved []string
			for _, h := range cs.held {
				if h.Saved() {
					saved = append(saved, h.Path())
				}
			}
			if f := faultOf(err); f != nil {
				sayFault(stderr, asksJSON(args), args, err, f, saved...)
			} else {
				for _, path := range saved {
					fmt.Fprintf(stderr, "%s was saved before the failure\n", path)
				}
				fmt.Fprintln(stderr, "error:", err)
			}
			code = 1
		}
	}()
	xlsx.Journal = func(path string, before, after []byte) {
		if unclaimed != nil && !cs.done && !cs.has(path) {
			unclaimed(path)
		}
		cs.undoErr = undo.Record(path, before, after, command)
		cs.recorded = cs.undoErr == nil
		if cs.undoErr != nil && cs.undoErr != undo.ErrDisabled {
			cs.undoErr = fmt.Errorf("could not record undo history: %w", cs.undoErr)
			fmt.Fprintln(stderr, "warning:", cs.undoErr)
		}
	}
	xlsx.Opening = func(_, note string) { fmt.Fprintln(stderr, "warning:", note) }
	timing := &xlsx.BatchTime{}
	if code, done := mainThin(args, &stdin, stdout, stderr, cs, timing); done {
		return code
	}
	a := &app{claims: cs, batchTime: timing, stdin: stdin, stdout: stdout, stderr: stderr, tty: isTerminal(stdout)}
	a.scriptTimeout = scriptTimeout
	return a.finish(run(a, args))
}

// run runs a command. finish says what became of the file, after the save.
func run(a *app, args []string) error {
	a.args = args
	stdout, stderr := a.stdout, a.stderr
	root := a.root()
	a.json = requestedJSON(root, args)
	root.SetIn(a.stdin)
	root.SetOut(stdout)
	root.SetErr(stderr)
	err := execute(root, args)
	a.tell(err == nil || err == errSilent)
	if (err == nil || err == errSilent) && !a.json {
		a.printChange(a.changeReport())
	}
	return err
}

func (a *app) finish(err error) int {
	if a.pendingJSON != nil {
		if e := a.writeJSON(a.pendingJSON); e != nil {
			err = e
		}
	}
	if !a.json && (err == nil || err == errSilent) {
		if cmd := a.undoCommand(); cmd != "" {
			a.printf("undo with: %s\n", cmd)
		} else if a.offerUndo != "" && a.claims.undoErr == undo.ErrDisabled {
			a.printf("%s\n", a.claims.undoErr)
		}
	}
	// What is left to finish stands last; a hint of what to look at next
	// would only hide it.
	if a.json || err != nil && err != errSilent || !a.printFinish(a.changed) {
		for _, h := range a.hints {
			fmt.Fprint(a.stdout, h)
		}
	}
	if err != nil {
		if err != errSilent {
			a.printError(err)
		}
		return exitOf(err)
	}
	return 0
}

// tell says what a command met on its way: rows it left out, and what is wrong with a file.
func (a *app) tell(done bool) {
	a.tellLeft(done)
	if done && !a.json {
		if a.claims != nil && a.claims.excel != "" {
			fmt.Fprintln(a.stderr, "warning:", a.claims.excel)
		}
		for _, t := range a.damage {
			fmt.Fprintln(a.stderr, "warning:", t)
		}
	}
	for _, t := range a.told {
		fmt.Fprintln(a.stderr, "warning:", t)
	}
}

// tellLeft says which rows it left out.
func (a *app) tellLeft(done bool) {
	if a.json {
		return
	}
	to := a.stdout
	for _, t := range a.leaves {
		if done {
			fmt.Fprintf(to, "note: %s\n", t)
		}
	}
}

// closed refuses to make anything of a damaged or incomplete file.
func closed(path string, wb *grid.Workbook) error {
	if err := xlsx.Damage(wb); err != nil {
		return fmt.Errorf("nothing was written: %s: %w", path, err)
	}
	if wb.OpenQuote == 0 {
		return nil
	}
	return fmt.Errorf("nothing was written: %s: %w", path, input.OpenQuote(wb.OpenQuote))
}

// resolve takes the same cells for a command's target and for a reference
// expanded in a formula. Neither may silently stop at a break in the data.
func (a *app) resolve(wb *grid.Workbook, ref string) (string, *grid.Range, error) {
	sheet, r, blocks, err := analyze.ResolveWithBlocks(wb, ref)
	if blocks != nil {
		a.leftOutOf(wb, wb.Sheet(sheet), *r, blocks)
	}
	return sheet, r, err
}

// leftOut names totals and later blocks when the command inferred the end.
func (a *app) leftOut(wb *grid.Workbook, sheet, ref string, r *grid.Range) {
	s := wb.Sheet(sheet)
	if s == nil || r == nil {
		return
	}
	if given, err := grid.ParseRef(ref, wb.HasSheet); err == nil && given.Range != nil && given.Range.R2 == r.R2 {
		return
	}
	if s.TableAt(*r) != nil {
		return
	}
	if part := strings.ToLower(ref); r.Rows() == 1 && (strings.Contains(part, "#headers") || strings.Contains(part, "#totals")) {
		return
	}
	a.leftOutOf(wb, s, *r, analyze.Regions(wb, s))
}

func (a *app) leftOutOf(wb *grid.Workbook, s *grid.Sheet, r grid.Range, blocks []analyze.Region) {
	total, block := analyze.LeftOut(wb, s, r, blocks)
	if total != "" && !slices.Contains(a.leaves, total) {
		a.leaves = append(a.leaves, total)
	}
	if below, n := block.Below(s); n > 0 {
		all := r
		all.R2 = below.R2
		t := fmt.Sprintf("%s stops at row %d. Rows with data in %s are left out (%d). To include the gap and those rows give %s", grid.FormatRef(s.Name, r), r.R2, below, n, cliRef(s.Name, all))
		if total != "" {
			t += fmt.Sprintf(" (also includes the total in row %d)", block.R2)
		}
		if !slices.Contains(a.leaves, t) {
			a.leaves = append(a.leaves, t)
		}
	}
}

func (a *app) printError(err error) {
	if f := faultOf(err); f != nil {
		sayFault(a.stderr, a.json, a.args, err, f)
		return
	}
	if a.json {
		enc := json.NewEncoder(a.stderr)
		enc.Encode(map[string]string{"error": err.Error()})
	} else {
		fmt.Fprintln(a.stderr, "error:", err)
	}
}

func isTerminal(w io.Writer) bool {
	f, ok := w.(*os.File)
	if !ok {
		return false
	}
	st, err := f.Stat()
	return err == nil && st.Mode()&os.ModeCharDevice != 0
}

func (a *app) root() *cobra.Command {
	root := &cobra.Command{
		Use:   "sheets",
		Short: "Read, write and format spreadsheets from the command line, built for AI agents",
		Long: `sheets reads, writes and formats Excel workbooks (.xlsx) and CSV files, with
output sized for an agent's context window: start with an overview and
drill down.

  sheets info book.xlsx            what is in the file
  sheets peek book.xlsx Sales      column types and stats for a sheet
  sheets read book.xlsx Sales!A1:F20
  sheets write book.xlsx Sales!A1 < data.tsv
  sheets fmt book.xlsx             apply the house style

Run 'sheets agent-docs' for a guide written for AI agents (the instructions
of the agent skill and its topics; 'sheets agent-docs all' prints all of
it), and 'sheets skill --install' to install the skill.

Once a day, beside a command and in the background, sheets reads one small file
of its latest release from github.com, and says in one line when there is a
newer version. It sends nothing about you, the machine or a workbook.
SHEETS_UPDATE=off, or 'sheets update --off' for good, ends both.`,
		SilenceUsage:  true,
		SilenceErrors: true,
		Version:       version(),
	}
	root.PersistentFlags().BoolVar(&a.json, "json", false, "print JSON instead of text")
	root.PersistentFlags().BoolVar(&a.dryRun, "dry-run", false, "show what a change would do without saving it")
	root.PersistentPreRunE = func(cmd *cobra.Command, args []string) error {
		if deferred[cmd.Name()] {
			return nil // once it has read what stands on its input
		}
		return a.claimFor(cmd, args)
	}
	root.AddCommand(a.infoCmd(), a.peekCmd(), a.readCmd(), a.findCmd(), a.queryCmd(), a.lintCmd(), a.checkCmd(), a.diffCmd(), a.chartCmd(), a.renderCmd(), a.writeCmd(), a.setCmd(), a.fmtCmd(), a.styleCmd(), a.condCmd(), a.validateCmd(), a.viewCmd(),
		a.clearCmd(), a.copyCmd(), a.moveCmd(), a.fillCmd(), a.sortCmd(), a.filterCmd(), a.replaceCmd(), a.noteCmd(), a.linkCmd(), a.nameCmd(), a.convertCmd(), a.doCmd(), a.scriptCmd(),
		a.linesCmd(false), a.linesCmd(true), a.tableCmd(), a.sheetCmd(), a.undoCmd(), a.docsCmd(), a.functionsCmd(), a.skillCmd(), a.updateCmd(), a.versionCmd())
	root.CompletionOptions.HiddenDefaultCmd = true
	return root
}

func version() string {
	if Version != "" {
		return Version
	}
	if bi, ok := debug.ReadBuildInfo(); ok && bi.Main.Version != "" && bi.Main.Version != "(devel)" {
		return bi.Main.Version
	}
	return "dev"
}

// printJSON prints compact JSON (indented on a terminal): agents pay for
// every space.
func (a *app) printJSON(v any) error {
	v = withChange(v, a.changeReport())
	if len(a.told) != 0 {
		v = withNotice(v, "file_warning", strings.Join(a.told, "\n"))
		a.told = nil // already said, including for --format json in a held command
	}
	if a.thin {
		a.pendingJSON = v
		return nil
	}
	return a.writeJSON(v)
}

func (a *app) undoCommand() string {
	if a.offerUndo != "" && a.claims != nil && a.claims.recorded {
		return "sheets undo " + fileArgument(a.offerUndo)
	}
	return ""
}

// fileArgument quotes a file that is the last word of a suggested command.
func fileArgument(file string) string {
	if strings.HasPrefix(file, "-") {
		return "-- " + shellQuote(file)
	}
	return shellQuote(file)
}

func (a *app) writeJSON(v any) error {
	if len(a.leaves) > 0 {
		v = withNotice(v, "left_out", strings.Join(a.leaves, "\n"))
	}
	if len(a.damage) != 0 {
		v = withNotice(v, "damage_warning", strings.Join(a.damage, "\n"))
	}
	if a.claims != nil {
		if a.claims.excel != "" {
			v = withNotice(v, "excel_warning", a.claims.excel)
		}
		if err := a.claims.undoErr; err != nil {
			v = withNotice(v, "undo_warning", err.Error())
		} else if cmd := a.undoCommand(); cmd != "" {
			v = withNotice(v, "undo", cmd)
		}
	}
	enc := json.NewEncoder(a.stdout)
	enc.SetEscapeHTML(false)
	if a.tty {
		enc.SetIndent("", "  ")
	}
	return enc.Encode(v)
}

// withNotice appends to a command's object without decoding it again.
// "warnings" can't carry this: for check it's a count, not a list.
func withNotice(v any, field, text string) any {
	b, ok := v.(json.RawMessage) // withChange has already encoded it
	if !ok {
		var err error
		if b, err = marshalPlain(v); err != nil {
			return v
		}
	}
	if len(b) < 2 || b[0] != '{' {
		// A schema listing is an array. Only wrap a damaged result.
		return map[string]any{"result": v, field: text}
	}
	add, _ := marshalPlain(map[string]string{field: text})
	if len(b) == 2 {
		return json.RawMessage(add)
	}
	add[0] = ','
	return json.RawMessage(slices.Concat([]byte(b[:len(b)-1]), add))
}

func (a *app) printf(format string, args ...any) {
	fmt.Fprintf(a.stdout, format, args...)
}

// say prints a line on what a command did. A quiet batch (do -q) shows it only where it needs
// a look: something nobody asked for, or nothing done. All else that is printed it shows.
func (a *app) say(look bool, format string, args ...any) {
	b, inBatch := a.stdout.(*bytes.Buffer)
	if !inBatch || look {
		a.printf(format, args...)
		return
	}
	from := b.Len()
	a.printf(format, args...)
	a.dull = append(a.dull, [2]int{from, b.Len()})
}

// hint prints a suggested next command. Hints go to stdout in text mode,
// where an agent reads them, and are carried in the JSON otherwise.
func (a *app) hint(format string, args ...any) {
	if a.batch {
		return
	}
	a.hints = append(a.hints, fmt.Sprintf("next: "+format+"\n", args...))
}

// shellQuote quotes an argument for a suggested command line.
func shellQuote(s string) string { return words.Quote(s) }

// xlsxOnly refuses a CSV file for what needs a workbook, saying why.
func xlsxOnly(path, why string) error {
	if kind, err := book.FormatOf(path); err == nil && kind == "csv" {
		return fmt.Errorf("%s is a CSV file: %s", path, why)
	}
	return nil
}

// open reads a workbook. What is wrong with the file is told once the command has run.
func (a *app) open(path string) (*grid.Workbook, error) {
	wb, err := book.Open(path)
	if err == nil {
		a.wrong(path, wb)
	}
	return wb, err
}

func (a *app) wrong(path string, wb *grid.Workbook) {
	if err := xlsx.Damage(wb); err != nil {
		warning := filepath.Base(path) + ": results may be incomplete or wrong. " + err.Error()
		if !slices.Contains(a.damage, warning) {
			a.damage = append(a.damage, warning)
		}
	}
	a.fileNotes(path, wb.Told)
}

func (a *app) fileNotes(path string, notes []string) {
	for _, t := range notes {
		if t = filepath.Base(path) + ": " + t; !slices.Contains(a.told, t) {
			a.told = append(a.told, t)
		}
	}
}

// target resolves a user reference to a sheet and a range clipped to the
// used area. An empty ref means the first visible sheet.
func target(wb *grid.Workbook, ref string) (*grid.Sheet, grid.Range, bool, error) {
	r, err := grid.ParseRef(ref, wb.HasSheet)
	if err != nil {
		return nil, grid.Range{}, false, err
	}
	var s *grid.Sheet
	if r.Sheet == "" {
		s = wb.FirstVisible()
		if s == nil {
			return nil, grid.Range{}, false, errors.New("workbook has no sheets")
		}
	} else if s = wb.Sheet(r.Sheet); s == nil {
		return nil, grid.Range{}, false, wb.NoWorksheet(r.Sheet)
	}
	used := s.Used()
	if r.Range == nil {
		return s, used, false, nil
	}
	rg := *r.Range
	if rg.OpenDown() {
		rg.R2 = max(used.R2, rg.R1)
	}
	if rg.OpenRight() {
		rg.C2 = max(used.C2, rg.C1)
	}
	return s, rg, true, nil
}

// cliRef renders a sheet-qualified range for a suggested command. The
// sheets parser splits on the last '!', so sheet names need no Excel-style
// quoting; the shell quoting is enough.
func cliRef(sheet string, r grid.Range) string {
	if strings.Contains(sheet, "!") {
		return shellQuote(grid.FormatRef(sheet, r))
	}
	return shellQuote(sheet + "!" + r.String())
}

func plural(n int, word string) string {
	if n == 1 {
		return "1 " + word
	}
	suffix := "s"
	switch {
	case strings.HasSuffix(word, "series"):
		suffix = ""
	case strings.HasSuffix(word, "ch") || strings.HasSuffix(word, "s") || strings.HasSuffix(word, "x"):
		suffix = "es"
	case strings.HasSuffix(word, "y") && !strings.ContainsRune("aeiou", rune(word[len(word)-2])):
		word, suffix = word[:len(word)-1], "ies"
	}
	return grid.FormatNumber(float64(n)) + " " + word + suffix
}

var negativeNumber = regexp.MustCompile(`^-[0-9.$€£¥]`)

// negatives keeps values like -5 or -$1,200 from being read as flags: when
// args hold one, the flags move in front of a -- and the values after it.
func negatives(root *cobra.Command, args []string) []string {
	has := false
	for _, a := range args {
		if a == "--" {
			return args
		}
		if negativeNumber.MatchString(a) {
			has = true
		}
	}
	if !has {
		return args
	}
	cmd, rest, err := root.Find(args)
	if err != nil {
		return args
	}
	path := args[:len(args)-len(rest)]
	fs := cmd.Flags()
	fs.AddFlagSet(cmd.InheritedFlags())
	var flags, values []string
	for i := 0; i < len(rest); i++ {
		a := rest[i]
		var f *pflag.Flag
		switch {
		case strings.HasPrefix(a, "--") && len(a) > 2:
			name, _, hasValue := strings.Cut(a[2:], "=")
			if f = fs.Lookup(name); f != nil && hasValue {
				flags = append(flags, a)
				continue
			}
		case strings.HasPrefix(a, "-") && len(a) == 2:
			f = fs.ShorthandLookup(a[1:])
		}
		if f == nil {
			values = append(values, a)
			continue
		}
		flags = append(flags, a)
		if f.NoOptDefVal == "" && i+1 < len(rest) {
			i++
			flags = append(flags, rest[i])
		}
	}
	out := append(append(append([]string{}, path...), flags...), "--")
	return append(out, values...)
}
