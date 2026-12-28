package cli

import (
	"bytes"
	"errors"
	"io"
	"os"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/xlsx"
)

// thinCommands are those the full editor does and that leave most rows of a file as they
// are: on a file they are run without its rows, too, and write what they did around them
// (see xlsx.OnDisk). Rows put in or taken out are streamed.
var thinCommands = map[string]bool{"view": true, "style": true, "note": true, "link": true,
	"clear": true, "copy": true, "move": true, "fill": true, "replace": true, "cond": true, "validate": true,
	"rows": true, "cols": true, "table": true, "chart": true}

func thinOnDisk(args []string) bool {
	rows := false
	for _, a := range args {
		switch {
		case len(a) > 0 && a[0] == '-':
		case rows:
			return a != "insert" && a != "delete"
		case !thinCommands[a]:
			return false
		case a != "rows":
			return true
		default:
			rows = true
		}
	}
	return false
}

// batchedThin are the other commands that go without the rows between lines of a batch
// that do: they are streamed when they stand alone, or change nothing. Not info, which says
// how large the file is.
var batchedThin = map[string]bool{"set": true, "write": true, "name": true, "sort": true, "read": true, "peek": true, "find": true}

// thinBatch is thinOnDisk for a batch: args are those of do, and read gives a file it names,
// or what stands on its input for "".
func thinBatch(args []string, read func(name string) ([]byte, error)) (steps []step, ok bool) {
	if !slices.Contains(args, "do") {
		return nil, false
	}
	root := (&app{}).root()
	cmd, rest, err := root.Find(negatives(root, args))
	if err != nil || cmd == root || cmd.Name() != "do" || cmd.ParseFlags(rest) != nil {
		return nil, false
	}
	words := cmd.Flags().Args()
	if len(words) > 0 && isWorkbookPath(words[0]) {
		words = words[1:]
	}
	script, _ := cmd.Flags().GetString("file")
	src := []byte(strings.Join(words, "\n"))
	if len(words) == 0 {
		if src, err = read(script); err != nil {
			return nil, false
		}
	}
	steps, err = parseScript(string(src))
	if err != nil {
		return nil, false
	}
	lines := make([][]string, len(steps))
	for i, st := range steps {
		lines[i] = st.args
	}
	return steps, thinLines(lines)
}

// thinLines tells whether a batch of these commands goes without the rows where its lines
// can: there is one that needs the full editor, which would write the whole file for it.
func thinLines(lines [][]string) bool {
	return !slices.ContainsFunc(lines, func(l []string) bool { return len(l) == 0 }) && slices.ContainsFunc(lines, thinOnDisk)
}

// needsRows tells of a line of such a batch that it works on the file, rows and all.
func needsRows(line []string) bool { return !thinCommands[line[0]] && !batchedThin[line[0]] }

// errNeedsRows ends a run that is thrown away: a line needed the rows of the file.
var errNeedsRows = errors.New("a command needs the rows of the file")

// mainThin runs a command on a file without its rows. It is not done where that cannot
// be: nothing was written or said then, and in has still to be read.
func mainThin(args []string, in *io.Reader, stdout, stderr io.Writer, cs *claims, timing *xlsx.BatchTime) (code int, done bool) {
	if xlsx.StreamFrom() < 0 || Whole {
		return 0, false
	}
	var input []byte // of a batch, for each time it is run
	steps, batch := thinBatch(args, func(name string) ([]byte, error) {
		if name != "" {
			return os.ReadFile(name)
		}
		if f, ok := (*in).(*os.File); ok && isTerminal(f) {
			return nil, errors.New("there is no script")
		}
		var err error
		input, err = io.ReadAll(*in)
		*in = bytes.NewReader(input)
		return input, err
	})
	if batch && checkSteps(steps) != nil {
		return 0, false
	}
	if !batch && !thinOnDisk(args) {
		return 0, false
	}
	defer func() {
		if input != nil {
			*in = bytes.NewReader(input)
		}
	}()
	file := (&app{}).fileOf(args)
	kind, err := book.FormatOf(file)
	if err != nil || kind != "xlsx" {
		return 0, false
	}
	first := &app{claims: cs, json: requestedJSON(args), stderr: stderr}
	if !slices.Contains(args, "--dry-run") && first.saves(args, steps) {
		if err := first.claim(file); err != nil {
			first.printError(err)
			return exitOf(err), true
		}
	}
	var by *xlsx.Thin
	for {
		var b *xlsx.Batch
		if b, by, err = xlsx.OnDisk(file, batch, by); err != nil {
			return 0, false // the command says it
		}
		if code, done, again := runThin(b, by, args, *in, stdout, stderr, cs, timing); !again {
			return code, done
		}
		if input != nil {
			*in = bytes.NewReader(input)
		}
	}
}

// runThin is a run of mainThin; again, where a line of a batch needed the rows and it is
// to be run once more with them for that command alone.
func runThin(b *xlsx.Batch, by *xlsx.Thin, args []string, in io.Reader, stdout, stderr io.Writer, cs *claims, timing *xlsx.BatchTime) (code int, done, again bool) {
	defer b.End()
	var out, errs bytes.Buffer
	a := &app{claims: cs, batchTime: timing, stdin: in, stdout: &out, stderr: &errs, tty: isTerminal(stdout), thin: true}
	err := run(a, args)
	if why := by.Why(); why != "" {
		if WentWhole != nil {
			WentWhole(why)
		}
		return 0, false, by.Again()
	}
	if err := b.Commit(); err != nil {
		a.stderr = stderr
		a.printError(err)
		return exitOf(err), true, false
	}
	code = a.finish(err)
	stdout.Write(out.Bytes())
	stderr.Write(errs.Bytes())
	return code, true, false
}

// saves tells whether a command line may save its file: a batch, whether one of its lines may.
func (a *app) saves(args []string, batch []step) bool {
	if batch != nil {
		return a.changes(batch)
	}
	return a.changes([]step{{args: args}})
}

// fileOf is the file a command names, "" for none.
func (a *app) fileOf(args []string) string {
	root := a.root()
	cmd, rest, err := root.Find(negatives(root, args))
	if err != nil || cmd == root || cmd.ParseFlags(rest) != nil {
		return ""
	}
	return cmd.Flags().Arg(0)
}
