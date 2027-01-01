package cli

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"reflect"
	"regexp"
	"runtime"
	"strings"

	"github.com/eemax/sheets/internal/fault"
	"github.com/spf13/pflag"
)

// What a person is told of a fault of sheets' own ends with lines they can paste into a
// report. Nothing is sent. The lines are made of what this program knows by itself: names of
// its commands, its flags and its functions. Of the words of the command there is how many, of
// a panic only what Go's runtime says, whose numbers go too: a message of sheets, or of a
// package it uses, may hold a cell, a name or a path, so there is its type alone.

const (
	faultSaid  = "sheets itself went wrong here, which is a fault of its own to mend"
	reportTo   = "https://github.com/eemax/sheets/issues/new"
	framesMost = 8
)

// faultOf is the fault an error is or wraps, nil for none, and for what a program ended.
func faultOf(err error) *fault.Fault {
	f := (*fault.Fault)(nil)
	if !errors.As(err, &f) || fault.Ended(err) {
		return nil
	}
	return f
}

// faultReport is the lines to paste.
func faultReport(args []string, f *fault.Fault) string {
	out := fmt.Sprintf("sheets %s, %s/%s, %s\n", version(), runtime.GOOS, runtime.GOARCH, runtime.Version())
	out += "command: " + commandShape(args) + "\n"
	out += "fault: " + faultKind(f.Value) + "\n"
	for i, frame := range faultFrames(string(f.Stack)) {
		out += map[bool]string{true: "at: ", false: "    "}[i == 0] + frame + "\n"
	}
	return out
}

// commandShape is the command, how many words it was given, and the names of its flags.
func commandShape(args []string) (out string) {
	out = "sheets"
	defer func() { recover() }() // what is wrong may be in here
	root := (&app{}).root()
	args = negatives(root, args)
	cmd, rest, err := root.Find(args)
	if err != nil || cmd == root {
		return out
	}
	shape := cmd.CommandPath()
	if cmd.ParseFlags(rest) != nil {
		return shape
	}
	if n := cmd.Flags().NArg(); n > 0 {
		shape += " (" + plural(n, "word") + ")"
	}
	cmd.Flags().Visit(func(f *pflag.Flag) { shape += " --" + f.Name })
	return shape
}

var digits = regexp.MustCompile(`[0-9]+`)

func faultKind(v any) string {
	t := reflect.TypeOf(v)
	if t == nil {
		return "panic(nil)"
	}
	name := t
	if name.Kind() == reflect.Pointer {
		name = name.Elem()
	}
	if err, ok := v.(runtime.Error); ok && name.PkgPath() == "runtime" {
		return digits.ReplaceAllString(err.Error(), "N")
	}
	return "a panic with a " + t.String()
}

// sourceAt finds a file's name and line at the end of what Go says of a place. The folders
// before it are of who built it, and may have any name.
var sourceAt = regexp.MustCompile(`[/\\]([A-Za-z0-9_.-]+\.(?:go|s):[0-9]+)(?: \+0x[0-9a-f]+)?\r?$`)

// faultFrames are the functions it happened in, the innermost first, out of a stack as Go
// writes it: two lines each, a function with its arguments and its file.
func faultFrames(stack string) (out []string) {
	lines := strings.Split(stack, "\n")
	for i, line := range lines { // what stands before the first panic is how it was caught
		if strings.HasPrefix(line, "panic(") {
			out = out[:0]
			continue
		}
		at := strings.LastIndexByte(line, '(')
		if at <= 0 || strings.HasPrefix(line, "\t") || i+1 == len(lines) || !strings.HasPrefix(lines[i+1], "\t") {
			continue
		}
		name := line[:at]
		if strings.HasPrefix(name, "github.com/spf13/cobra.") {
			break // from here on it is how any command is run
		}
		if strings.HasPrefix(name, "runtime.") || strings.HasPrefix(name, "created by ") {
			continue
		}
		file := sourceAt.FindStringSubmatch(lines[i+1])
		if file == nil {
			continue
		}
		out = append(out, strings.TrimPrefix(name, "github.com/eemax/sheets/")+" "+file[1])
	}
	return out[:min(len(out), framesMost)]
}

// asksJSON tells whether the errors of a command are to be JSON, also where it is not known
// how far it came.
func asksJSON(args []string) (is bool) {
	defer func() { recover() }() // what is wrong may be in here
	return requestedJSON((&app{}).root(), args)
}

// sayFault is all that is said of it: not the panic's own words, which may hold anything.
// saved are the files that were written before it. A person has to know them, and a report
// has not.
func sayFault(w io.Writer, inJSON bool, args []string, err error, f *fault.Fault, saved ...string) {
	said := faultSaid
	if strings.Contains(err.Error(), "nothing was saved") { // a batch or a script, around it
		said += "; nothing was saved"
	}
	report := faultReport(args, f)
	if inJSON {
		out := map[string]any{"error": said, "report_at": reportTo, "report": report}
		if len(saved) > 0 {
			out["saved"] = saved
		}
		json.NewEncoder(w).Encode(out)
		return
	}
	for _, path := range saved {
		fmt.Fprintf(w, "%s was saved before the failure\n", path)
	}
	fmt.Fprintf(w, "error: %s. Nothing is sent: to report it, paste these lines, which hold nothing of your data, at %s\n", said, reportTo)
	for line := range strings.Lines(report) {
		fmt.Fprint(w, "  ", line)
	}
}
