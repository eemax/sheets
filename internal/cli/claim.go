package cli

import (
	"errors"
	"fmt"
	"os"
	"os/signal"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"syscall"
	"time"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/claim"
	"github.com/eemax/sheets/internal/fault"
	"github.com/spf13/cobra"
	"github.com/spf13/pflag"
)

// Commands that may save a file go one after the other: each claims the file before it reads
// it, and keeps it until it has said what it did (package claim). Those that only read, and
// dry runs, never wait.

// exitBusy is the exit status of a command that changed nothing because someone else was at
// the file: the same command can be run again.
const exitBusy = 3

func exitOf(err error) int {
	if busy := (*claim.Busy)(nil); errors.As(err, &busy) {
		return exitBusy
	}
	return 1
}

// patience is how long a command waits for its file; SHEETS_WAIT gives other seconds.
const patience = time.Minute

func waitFor() time.Duration {
	if s, err := strconv.ParseFloat(os.Getenv("SHEETS_WAIT"), 64); err == nil && s >= 0 && s < 1e6 {
		return time.Duration(s * float64(time.Second))
	}
	return patience
}

// deferred are the commands that read their input before they claim: it may come from another
// command on the same file, which has to end first, or take its time.
var deferred = map[string]bool{"do": true, "script": true, "write": true}

// writes tells of each command, by its words, whether it may save the file it is given
// first, with its flags read. TestEveryCommandClaims has every command stand here.
var writes = map[string]func(cmd *cobra.Command, args []string) bool{
	"info": never, "peek": never, "read": never, "find": never, "lint": never, "diff": never, "render": never,
	"agent-docs": never, "functions": never, "skill": never, "update": never, "version": never,
	"query":    with("into"),
	"check":    with("fix"),
	"fmt":      unless("check", "list-presets"),
	"undo":     unless("list"),
	"name":     unless("list"),
	"note":     unless("list"),
	"link":     unless("list"),
	"cond":     unless("list"),
	"validate": unless("list"),
	"style":    unless("list", "show"),
	"view": func(cmd *cobra.Command, _ []string) bool { // with no flag it reports
		changes := false
		cmd.LocalNonPersistentFlags().VisitAll(func(f *pflag.Flag) { changes = changes || f.Changed })
		return changes
	},
	"filter": func(cmd *cobra.Command, args []string) bool {
		return len(args) > 2 || with("clear", "off", "reapply")(cmd, args)
	},
	"chart list": never,
	"write":      always, "set": always, "clear": always,
	"copy": always, "move": always, "fill": always, "sort": always, "replace": always, "convert": always, "do": always, "script": always,
	"rows insert": always, "rows delete": always, "rows group": always, "rows ungroup": always, "rows fold": always, "rows unfold": always,
	"cols insert": always, "cols delete": always, "cols group": always, "cols ungroup": always, "cols fold": always, "cols unfold": always,
	"table add": always, "table resize": always, "table rename": always, "table total": always, "table style": always, "table remove": always,
	"sheet add": always, "sheet rename": always, "sheet delete": always, "sheet copy": always, "sheet redate": always,
	"sheet move": always, "sheet hide": always, "sheet show": always,
	"chart add": always, "chart set": always, "chart delete": always,
}

func never(*cobra.Command, []string) bool  { return false }
func always(*cobra.Command, []string) bool { return true }

// with is for a command that saves with one of these flags, unless for one that does not.
func with(flags ...string) func(*cobra.Command, []string) bool {
	return func(cmd *cobra.Command, _ []string) bool {
		for _, f := range flags {
			if v := cmd.Flags().Lookup(f); v != nil && v.Changed && v.Value.String() != "false" {
				return true
			}
		}
		return false
	}
}

func unless(flags ...string) func(*cobra.Command, []string) bool {
	return func(cmd *cobra.Command, args []string) bool { return !with(flags...)(cmd, args) }
}

// wordsOf are the words a command is called by, without the program's.
func wordsOf(cmd *cobra.Command) string {
	_, words, _ := strings.Cut(cmd.CommandPath(), " ")
	return words
}

func mayWrite(cmd *cobra.Command, args []string) bool {
	w, ok := writes[wordsOf(cmd)]
	return ok && w(cmd, args)
}

// claims are the files a run of the program holds.
type claims struct {
	held     []*claim.Claim
	excel    string // a workbook with an Excel owner file beside it
	done     bool   // the run is over
	recorded bool   // this command actually wrote an undo entry
	undoErr  error
}

func (c *claims) release() {
	for _, h := range c.held {
		h.Release()
	}
	c.held, c.done = nil, true
}

func (c *claims) has(path string) bool {
	return slices.ContainsFunc(c.held, func(h *claim.Claim) bool { return h.Is(path) })
}

func (c *claims) unchanged(path string) bool {
	for _, h := range c.held {
		if h.Is(path) {
			return !h.Saved()
		}
	}
	return false
}

// unclaimed is told of a file saved without a claim: tests have it end them.
var unclaimed func(path string)

// claimFor claims the file a command may save.
func (a *app) claimFor(cmd *cobra.Command, args []string) error {
	if a.claims == nil || a.dryRun || !mayWrite(cmd, args) {
		return nil
	}
	file := 0
	if cmd.Name() == "convert" {
		file = 1
	}
	if len(args) <= file {
		return nil
	}
	return a.claim(args[file])
}

func (a *app) claim(file string) error {
	if a.claims == nil {
		return nil
	}
	if a.claims.has(file) {
		return nil
	}
	h, err := claim.Take(file, waitFor())
	if err == nil {
		a.claims.held = append(a.claims.held, h)
		if kind, _ := book.FormatOf(file); kind == "xlsx" {
			owner := filepath.Join(filepath.Dir(file), "~$"+filepath.Base(file))
			if st, e := os.Stat(owner); e == nil && st.Mode().IsRegular() {
				a.claims.excel = fmt.Sprintf("Excel may have %s open (%s is present). Saving there can overwrite these changes", file, filepath.Base(owner))
			}
		}
	}
	return err
}

// changes tells whether a batch has a command that may save.
func (a *app) changes(steps []step) bool {
	for _, st := range steps {
		root := (&app{}).root()
		cmd, rest, err := root.Find(negatives(root, st.args))
		if err != nil || cmd == root || cmd.ParseFlags(rest) != nil {
			return true
		}
		args := cmd.Flags().Args()
		if len(args) == 0 || !isWorkbookPath(args[0]) {
			args = append([]string{""}, args...)
		}
		if mayWrite(cmd, args) {
			return true
		}
	}
	return false
}

// EndOnSignal has an interrupted program say what became of its work, and leave no file of
// its own behind: a change that was saved stays, and is not passed over in silence.
func EndOnSignal(stderr *os.File) {
	// Output often goes through head. Losing that reader must not interrupt
	// a save or skip the deferred release of a claim.
	signal.Ignore(syscall.SIGPIPE)
	c := make(chan os.Signal, 1)
	for _, sig := range []os.Signal{os.Interrupt, syscall.SIGTERM} {
		if !signal.Ignored(sig) { // as a shell has its background jobs ignore ctrl-C
			signal.Notify(c, sig)
		}
	}
	fault.Go("ending on a signal", func() {
		sig := <-c
		signal.Stop(c) // a second one ends it at once
		saved, at := claim.Abandon()
		for _, path := range saved {
			fmt.Fprintf(stderr, "interrupted after %s was saved: the change is in it\n", path)
		}
		if at && len(saved) == 0 {
			fmt.Fprintln(stderr, "interrupted: nothing was saved")
		}
		code := 130
		if sig == syscall.SIGTERM {
			code = 143
		}
		os.Exit(code)
	}, func(*fault.Fault) {})
}
