package cli

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"github.com/eemax/sheets/internal/book"
	"github.com/eemax/sheets/internal/words"
	"github.com/spf13/cobra"
)

// step is one command of a batch script.
type step struct {
	edit   batchEdit
	dryRun bool
	line   int    // where it starts in the script
	text   string // its first line, as written
	args   []string
	input  []byte // here-document, for write
	from   string // < file, for write
}

type doResult struct {
	File   string    `json:"file"`
	Saved  bool      `json:"saved"`
	DryRun bool      `json:"dry_run,omitempty"`
	Steps  []doEntry `json:"steps"`
	// Notes are what holds of the file as the batch left it: styling that
	// conditional formats paint over.
	Notes []string `json:"notes,omitempty"`
}

type doEntry struct {
	Line    int             `json:"line"`
	Command string          `json:"command"`
	Output  json.RawMessage `json:"output,omitempty"`
	// Failed is set for a check that found problems (lint, fmt --check):
	// the batch goes on.
	Failed bool `json:"failed,omitempty"`
}

// notInBatch are the commands a batch does not run: they work on other
// files, or on the file's history.
var notInBatch = map[string]string{
	"do": "a batch cannot run another", "script": "a script is a batch itself; run it on its own", "undo": "run it after the batch",
	"diff": "it compares two files", "render": "run it after the batch",
	"convert":    "it writes another file; run it after the batch",
	"agent-docs": "it is not about the file", "functions": "it is not about the file", "skill": "it is not about the file",
	"help": "it is not about the file", "completion": "it is not about the file", "update": "it is not about the file", "version": "it is not about the file",
}

func (a *app) doCmd() *cobra.Command {
	var script string
	var quiet bool
	cmd := &cobra.Command{
		Use:   "do <file> [-f script | command...]",
		Short: "Run many commands on one file in one save",
		Long: `Run one command per line, omitting 'sheets' and the file. Each sees earlier
changes. Formula calculation shares 15 seconds. Reads and saves
can take longer. One undo. Errors stop the batch without saving. Run script separately.

  sheets do report.xlsx <<'EOF'
  write Data!A1 -i sales.csv
  set Data!F1 Margin
  write Data!F2 <<END
  =D{r}/C{r}
  END
  fmt
  style 'Data[#Headers]' fill=lightblue color=black
  cond 'Data[Margin]' '< 0' color=red
  view Data --freeze B2
  EOF

The script comes from stdin, from a file with -f, or from the arguments
after the file, one command each (sheets do book.xlsx 'set A1 5' fmt).
Blank lines and lines starting with # are skipped; a line ending in \
continues on the next. A check that finds problems (lint, fmt --check)
prints them and the batch goes on. --quiet leaves out what each command did
where nothing about it needs a look: warnings, notes, new errors, results that
are unknown now and checks that found problems still show, under their command.
Quote as in a shell. Data for write comes from -i file, < file, or a
here-document (<<END ... END) inside the script. Reading commands (read,
peek, info, find, lint, query) show the file as the batch has left it so
far. --dry-run runs everything and saves nothing.`,
		Args: cobra.MinimumNArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			file := args[0]
			var src []byte
			var err error
			if len(args) > 1 {
				if script != "" {
					return errors.New("give the commands as arguments or with -f, not both")
				}
				src = []byte(strings.Join(args[1:], "\n"))
			} else if script != "" {
				src, err = a.readFile(script)
			} else if f, ok := a.stdin.(*os.File); ok && isTerminal(f) {
				return errors.New("no script: pipe commands on stdin or pass -f <file>")
			} else {
				src, err = io.ReadAll(a.stdin)
			}
			if err != nil {
				return err
			}
			steps, err := parseScript(string(src))
			if err != nil {
				return err
			}
			if len(steps) == 0 {
				return errors.New("the script has no commands")
			}
			if err := checkSteps(steps); err != nil {
				return err
			}
			if a.changes(steps) {
				if err := a.claimFor(cmd, args); err != nil {
					return err
				}
			}
			b, err := a.batchTime.Start(file)
			if err != nil {
				return err
			}
			defer b.End()
			a.begins(file, b)
			res := doResult{File: file, DryRun: a.dryRun}
			var failed []string
			next := 0
			show := func(line *lineOutput) error {
				// Collect file warnings only from lines we keep. A group
				// that needed to be replayed has discarded its output.
				for _, t := range line.cmd.damage {
					if !slices.Contains(a.damage, t) {
						a.damage = append(a.damage, t)
					}
				}
				for _, t := range line.cmd.told {
					if !slices.Contains(a.told, t) {
						a.told = append(a.told, t)
					}
				}
				a.skippedFormulas += line.cmd.skippedFormulas
				st, err := line.step, line.err
				out, loud := line.text()
				entry := doEntry{Line: st.line, Command: st.text}
				if err == errSilent {
					entry.Failed, err = true, nil
					failed = append(failed, fmt.Sprintf("line %d (%s)", st.line, st.text))
				}
				if a.json {
					if t := bytes.TrimSpace(out); len(t) > 0 {
						entry.Output = jsonOutput(t)
					}
				} else if quiet && err == nil && !entry.Failed {
					if len(loud) > 0 {
						a.printf("> %s\n", st.text)
						a.stdout.Write(loud)
					}
				} else {
					a.printf("> %s\n", st.text)
					a.stdout.Write(out)
				}
				res.Steps = append(res.Steps, entry)
				if err != nil {
					return fmt.Errorf("line %d (%s): %w; nothing was saved", st.line, st.text, err)
				}
				return nil
			}
			for i := 0; i < len(steps); {
				st := steps[i]
				if err := b.Line(st.args, needsRows(st.args)); err != nil {
					return err
				}
				// The first save settles the incoming file's cached results.
				// Later edits can use those results (e.g. to fit a column).
				// A run of names already requires a formula-free workbook.
				// Bounded sets need no displayed values (see startRun).
				ready := b.Changed() || (st.edit.names || len(st.edit.sets) > 0) && b.State() != nil
				if ready && i >= next && i+1 < len(steps) && strings.EqualFold(filepath.Ext(file), ".xlsx") {
					next = i + a.startRun(file, steps, i, b.Changed())
					if a.runEd != nil {
						lines, err := a.tryRun(b, file, steps[i:next])
						if err != nil {
							return err
						}
						if lines != nil {
							for _, line := range lines {
								if err := show(line); err != nil {
									return err
								}
							}
							i = next
							continue
						}
						// A warning or error needs the separate saves to tell
						// which line it belongs to. Retry up to next without sharing.
						if err := b.Line(st.args, needsRows(st.args)); err != nil {
							return err
						}
					}
				}
				line := a.runStep(file, st)
				if b.NeedsRows() {
					return errNeedsRows
				}
				if err := show(line); err != nil {
					return err
				}
				i++
			}
			if err := b.Settle(); err != nil {
				return err
			}
			a.ended(b)
			res.Notes = a.stylingPaintedOver(b)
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
			a.printSkipped(a.skippedFormulas)
			for _, n := range res.Notes {
				a.printf("note: %s\n", n)
			}
			found := ""
			if len(failed) > 0 {
				found = "; problems found by " + strings.Join(failed, ", ")
			}
			switch {
			case a.dryRun:
				a.printf("dry run: %s, nothing was saved%s\n", plural(len(steps), "command"), found)
			case res.Saved:
				a.printf("saved %s: %s%s\n", file, plural(len(steps), "command"), found)
			default:
				a.printf("%s: %s, no changes%s\n", file, plural(len(steps), "command"), found)
			}
			return nil
		},
	}
	cmd.Flags().StringVarP(&script, "file", "f", "", "read the script from this file instead of stdin")
	cmd.Flags().StringVarP(&script, "input", "i", "", "--file, by the name write has for it")
	cmd.Flags().MarkHidden("input")
	cmd.Flags().BoolVarP(&quiet, "quiet", "q", false, "say of a command only what needs a look, and what was saved")
	return cmd
}

// jsonOutput keeps one JSON document as is, and wraps several in an array.
func jsonOutput(b []byte) json.RawMessage {
	if json.Valid(b) {
		return b
	}
	var all []json.RawMessage
	dec := json.NewDecoder(bytes.NewReader(b))
	for {
		var v json.RawMessage
		if err := dec.Decode(&v); err != nil {
			break
		}
		all = append(all, v)
	}
	if out, err := json.Marshal(all); err == nil && len(all) > 0 {
		return out
	}
	out, _ := json.Marshal(string(b))
	return out
}

// batchArgs checks the command path without reading the workbook.
func batchArgs(root *cobra.Command, st step) (*cobra.Command, []string, error) {
	cmd, rest, err := root.Find(st.args)
	if err != nil || cmd == root {
		return nil, nil, fmt.Errorf("unknown command %q. Choose one of %s", st.args[0], commandChoices(root, notInBatch))
	}
	top := cmd
	for top.Parent() != root {
		top = top.Parent()
	}
	if why, ok := notInBatch[top.Name()]; ok {
		return nil, nil, fmt.Errorf("%s does not run in a batch: %s", top.Name(), why)
	}
	if cmd.HasSubCommands() {
		return nil, nil, fmt.Errorf("%s needs one of: %s", cmd.Name(), subNames(cmd))
	}

	return cmd, rest, nil
}

func checkSteps(steps []step) error {
	root := (&app{}).root()
	for i := range steps {
		st := &steps[i]
		cmd, rest, err := batchArgs(root, *st)
		if err == nil {
			// Parse exactly as for execution, including negative values. A flag
			// binds variables on the command, so never reuse it on another line.
			flagged := false
			for _, v := range rest {
				if strings.HasPrefix(v, "-") {
					flagged = true
					break
				}
			}
			if flagged {
				cmd.InitDefaultHelpFlag()
				args := negatives(root, st.args)
				err = cmd.ParseFlags(args[len(st.args)-len(rest):])
				st.dryRun, _ = cmd.Flags().GetBool("dry-run")
				rest = cmd.Flags().Args()
				root = (&app{}).root()
			}
			if err == nil {
				st.edit = planEdit(cmd, rest, st.input)
			}
		}
		if err != nil {
			return fmt.Errorf("line %d (%s): %w; nothing was saved", st.line, st.text, err)
		}
	}
	return nil
}

type lineOutput struct {
	step step
	err  error
	out  bytes.Buffer
	cmd  *app
}

// text returns the line's full output and what a quiet batch shows (see say).
func (l *lineOutput) text() (all, loud []byte) {
	all = l.out.Bytes()
	at := 0
	for _, d := range l.cmd.dull {
		loud = append(loud, all[at:d[0]]...)
		at = d[1]
	}
	return all, append(loud, all[at:]...)
}

func (a *app) runStep(file string, st step) *lineOutput {
	line := &lineOutput{step: st}
	line.err = a.executeStep(file, st, line)
	return line
}

func (a *app) executeStep(file string, st step, line *lineOutput) error {
	out := &line.out
	data := &heard{r: bytes.NewReader(st.input)}
	in := &app{stdin: data, stdout: out, stderr: out, json: a.json, batch: true, runEd: a.runEd, session: a.session, files: a.files}
	if st.dryRun {
		// A preview on one line must not move the batch's places.
		in.session = newSession(file)
	}
	line.cmd = in
	defer func() { a.filled = append(a.filled, in.filled...) }()
	if st.from != "" {
		b, err := a.readFile(st.from)
		if err != nil {
			return err
		}
		data.r = bytes.NewReader(b)
	}
	root := in.root()
	in.json = a.json // root() bound the flag, at its default
	_, rest, err := batchArgs(root, st)
	if err != nil {
		return err
	}
	names := st.args[:len(st.args)-len(rest)]
	args := append(append([]string{}, names...), file)
	if len(rest) > 0 && isWorkbookPath(rest[0]) {
		if !sameFile(rest[0], file) {
			return fmt.Errorf("a batch works on %s only; this line names %s", file, rest[0])
		}
		rest = rest[1:] // the file, written out of habit
	}
	root.SetOut(out)
	root.SetErr(out)
	err = execute(root, append(args, rest...))
	if !in.json {
		in.tellLeft(err == nil || err == errSilent) // what is wrong with the file is told once, at the end
	}
	if (err == nil || err == errSilent) && !data.read && (st.input != nil || st.from != "") {
		mark := "<<"
		if st.from != "" {
			mark = "< " + st.from
		}
		return fmt.Errorf("the data given with %s was not used: only write reads it, and not beside -i", mark)
	}
	return err
}

func subNames(c *cobra.Command) string { return commandChoices(c, nil) }

func commandChoices(c *cobra.Command, excluded map[string]string) string {
	var names []string
	for _, s := range c.Commands() {
		if s.Hidden || excluded[s.Name()] != "" {
			continue
		}
		names = append(names, s.Name())
	}
	return strings.Join(names, ", ")
}

func isWorkbookPath(s string) bool {
	_, err := book.FormatOf(s)
	return err == nil
}

func sameFile(a, b string) bool {
	if filepath.Clean(a) == filepath.Clean(b) {
		return true
	}
	x, err1 := filepath.Abs(a)
	y, err2 := filepath.Abs(b)
	return err1 == nil && err2 == nil && x == y || filepath.Base(a) == filepath.Base(b) && !strings.ContainsRune(a, filepath.Separator)
}

// parseScript splits a batch script into commands.
func parseScript(src string) ([]step, error) {
	lines := strings.Split(strings.ReplaceAll(src, "\r\n", "\n"), "\n")
	var steps []step
	for i := 0; i < len(lines); i++ {
		start := i
		text := strings.TrimSpace(lines[i])
		if text == "" || strings.HasPrefix(text, "#") {
			continue
		}
		line := lines[i]
		for strings.HasSuffix(line, `\`) && !strings.HasSuffix(line, `\\`) && i+1 < len(lines) {
			i++
			line = strings.TrimSuffix(line, `\`) + "\n" + lines[i]
		}
		ws, err := words.Split(line)
		if err != nil {
			return nil, fmt.Errorf("line %d: %w", start+1, err)
		}
		if len(ws) > 0 && ws[0].Text == "sheets" {
			ws = ws[1:]
		}
		if len(ws) == 0 {
			continue
		}
		st := step{line: start + 1, text: strings.TrimSpace(strings.SplitN(line, "\n", 2)[0])}
		// A here-document (<<END, <<'END', << END) or < file at the end.
		n := len(ws)
		switch last := ws[n-1]; {
		case last.Raw == "<<":
			err = errors.New("<< needs an end marker, like <<EOF")
		case strings.HasPrefix(last.Raw, "<<") && len(last.Raw) > 2:
			ws, st.input, i, err = hereDoc(ws[:n-1], strings.TrimPrefix(last.Text, "<<"), lines, i)
		case last.Raw != "<<" && n >= 2 && ws[n-2].Raw == "<<":
			ws, st.input, i, err = hereDoc(ws[:n-2], last.Text, lines, i)
		case n >= 2 && ws[n-2].Raw == "<":
			st.from, ws = last.Text, ws[:n-2]
		case strings.HasPrefix(last.Raw, "<") && !strings.HasPrefix(last.Raw, "<<") && len(last.Raw) > 1:
			st.from, ws = strings.TrimPrefix(last.Text, "<"), ws[:n-1]
		}
		if err != nil {
			return nil, fmt.Errorf("line %d: %w", start+1, err)
		}
		for _, w := range ws {
			st.args = append(st.args, w.Text)
		}
		if len(st.args) == 0 {
			return nil, fmt.Errorf("line %d: no command", start+1)
		}
		steps = append(steps, st)
	}
	return steps, nil
}

// hereDoc takes the lines after line i up to the one that is just marker
// (<<-marker: leading tabs removed).
func hereDoc(ws []words.Word, marker string, lines []string, i int) ([]words.Word, []byte, int, error) {
	strip := strings.HasPrefix(marker, "-")
	marker = strings.TrimPrefix(marker, "-")
	if marker == "" {
		return nil, nil, i, errors.New("<< needs an end marker, like <<EOF")
	}
	var body []string
	for j := i + 1; j < len(lines); j++ {
		l := lines[j]
		if strip {
			l = strings.TrimLeft(l, "\t")
		}
		if strings.TrimRight(l, " \t") == marker {
			text := strings.Join(body, "\n")
			if len(body) > 0 {
				text += "\n"
			}
			return ws, []byte(text), j, nil
		}
		body = append(body, l)
	}
	return nil, nil, i, fmt.Errorf("here-document has no closing %s line", marker)
}
