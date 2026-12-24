package cli

import (
	"bytes"
	"io"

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

// mainThin runs a command on a file without its rows. It is not done where that cannot
// be: nothing was written or said then.
func mainThin(args []string, stdin io.Reader, stdout, stderr io.Writer) (code int, done bool) {
	if !thinOnDisk(args) || xlsx.StreamFrom() < 0 || Whole {
		return 0, false
	}
	file := (&app{}).fileOf(args)
	if kind, err := book.FormatOf(file); err != nil || kind != "xlsx" {
		return 0, false
	}
	b, by, err := xlsx.OnDisk(file)
	if err != nil {
		return 0, false // the command says it
	}
	defer b.End()
	var out, errs bytes.Buffer
	a := &app{stdin: stdin, stdout: &out, stderr: &errs, tty: isTerminal(stdout)}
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
		return 1, true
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
