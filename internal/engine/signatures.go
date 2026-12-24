package engine

import (
	_ "embed"
	"maps"
	stdslices "slices"
	"strings"
	"sync"
)

//go:embed signatures.txt
var signatureLines string

// Arg is an argument of a function, by the name Excel has for it.
type Arg struct {
	Name     string
	Optional bool
	// Repeats: it goes on, with those beside it that do, as often as one likes.
	Repeats bool
}

// written are the functions a formula shows as an operator (A1#, @A1, A1:.A9),
// which nobody types by name.
var written = map[string]bool{"ANCHORARRAY": true, "SINGLE": true, "_TRO_ALL": true, "_TRO_LEADING": true, "_TRO_TRAILING": true}

// Functions lists what the engine computes, by the names people type.
func Functions() []string {
	return stdslices.DeleteFunc(stdslices.Sorted(maps.Keys(fns)), func(n string) bool { return written[n] })
}

// Signatures are the ways a function is called, each its arguments; one as a
// rule. The caller does not change them.
func Signatures(name string) [][]Arg { return signatures()[strings.ToUpper(name)] }

var signatures = sync.OnceValue(func() map[string][][]Arg {
	out := map[string][][]Arg{}
	for _, l := range strings.Split(signatureLines, "\n") {
		name, rest, ok := strings.Cut(l, "(")
		if !ok || strings.HasPrefix(l, "#") {
			continue
		}
		args := []Arg{}
		for _, a := range strings.Split(strings.TrimSuffix(rest, ")"), ",") {
			if a == "" {
				continue
			}
			as := Arg{Repeats: strings.HasSuffix(a, "*")}
			a = strings.TrimSuffix(a, "*")
			as.Optional = strings.HasPrefix(a, "[")
			as.Name = strings.Trim(a, "[]")
			args = append(args, as)
		}
		out[name] = append(out[name], args)
	}
	return out
})

// Written is a function with its arguments, as Excel shows it while it is typed.
func Written(name string, args []Arg) string {
	var b strings.Builder
	b.WriteString(name + "(")
	for i, a := range args {
		if i > 0 {
			b.WriteString(", ")
		}
		if a.Optional {
			b.WriteString("[" + a.Name + "]")
		} else {
			b.WriteString(a.Name)
		}
		if a.Repeats && (i+1 == len(args) || !args[i+1].Repeats) {
			b.WriteString(", ...")
		}
	}
	return b.String() + ")"
}
