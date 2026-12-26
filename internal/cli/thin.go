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

// batchedThin are the other commands a batch may have a line of and go from line to line
// without the rows: they are streamed when they stand alone, or change nothing. Not info,
// which says how large the file is.
var batchedThin = map[string]bool{"set": true, "write": true, "name": true, "sort": true, "read": true, "peek": true, "find": true}

// thinBatch is thinOnDisk for a batch: args are those of do, and read gives a file it names,
// or what stands on its input for "".
func thinBatch(args []string, read func(name string) ([]byte, error)) bool {
	if !slices.Contains(args, "do") {
		return false
	}
	root := (&app{}).root()
	cmd, rest, err := root.Find(negatives(root, args))
	if err != nil || cmd == root || cmd.Name() != "do" || cmd.ParseFlags(rest) != nil {
		return false
	}
	words := cmd.Flags().Args()
	if len(words) > 0 && isWorkbookPath(words[0]) {
		words = words[1:]
	}
	script, _ := cmd.Flags().GetString("file")
	src := []byte(strings.Join(words, "\n"))
	if len(words) == 0 {
		if src, err = read(script); err != nil {
			return false
		}
	}
	steps, err := parseScript(string(src))
	if err != nil {
		return false
	}
	lines := make([][]string, len(steps))
	for i, st := range steps {
		lines[i] = st.args
	}
	return thinLines(lines)
}

// thinLines tells whether a batch of these commands goes without the rows: all can, and
// there is one that needs the full editor.
func thinLines(lines [][]string) bool {
	return !slices.ContainsFunc(lines, func(l []string) bool { return len(l) == 0 || !thinCommands[l[0]] && !batchedThin[l[0]] }) &&
		slices.ContainsFunc(lines, thinOnDisk)
}

// mainThin runs a command on a file without its rows. It is not done where that cannot
// be: nothing was written or said then, and in has still to be read.
func mainThin(args []string, in *io.Reader, stdout, stderr io.Writer, cs *claims) (code int, done bool) {
	if xlsx.StreamFrom() < 0 || Whole {
		return 0, false
	}
	var input []byte // of a batch, for each time it is run
	batch := thinBatch(args, func(name string) ([]byte, error) {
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
	if !batch && !thinOnDisk(args) {
		return 0, false
	}
	defer func() {
		if input != nil {
			*in = bytes.NewReader(input)
		}
	}()
	file := (&app{}).fileOf(args)
	if kind, err := book.FormatOf(file); err != nil || kind != "xlsx" {
		return 0, false
	}
	first := &app{claims: cs, json: slices.Contains(args, "--json"), stderr: stderr}
	if !slices.Contains(args, "--dry-run") {
		if err := first.claim(file); err != nil {
			first.printError(err)
			return exitOf(err), true
		}
	}
	b, by, err := xlsx.OnDisk(file, batch)
	if err != nil {
		return 0, false // the command says it
	}
	defer b.End()
	var out, errs bytes.Buffer
	a := &app{claims: cs, stdin: *in, stdout: &out, stderr: &errs, tty: isTerminal(stdout)}
	code = run(a, args)
	if why := by.Why(); why != "" {
		if WentWhole != nil {
			WentWhole(why)
		}
		return 0, false
	}
	if err := b.Commit(); err != nil {
		a.stderr = stderr
		a.printError(err)
		return exitOf(err), true
	}
	stdout.Write(out.Bytes())
	stderr.Write(errs.Bytes())
	return code, true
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
