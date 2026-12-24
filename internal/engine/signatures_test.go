package engine

import (
	stdslices "slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

// The list of signatures has every function of the engine and no other, each with as
// many arguments as Excel was seen to take.
func TestSignatures(t *testing.T) {
	for name := range fns {
		if len(Signatures(name)) == 0 && !written[name] {
			t.Errorf("%s has no line in signatures.txt", name)
		}
	}
	for name := range written {
		if fns[name] == nil {
			t.Errorf("%s is no function of the engine", name)
		}
	}
	for name := range signatures() {
		if fns[name] == nil || written[name] {
			t.Errorf("signatures.txt has %s, which the engine does not", name)
		}
		if !formula.IsFunction(name) && name != "ISO.CEILING" { // it lists none of its own
			t.Errorf("Excel has no function %s", name)
		}
	}
	// Where Excel shows, or takes, something else than a call needs.
	other := map[string]string{
		"IF":     "Excel shows [value_if_true], and refuses IF(A1)",
		"LET":    "a file with LET(x,1) loads",
		"LAMBDA": "takes parameters", "MAP": "", "REDUCE": "loads with more", "SCAN": "", "MAKEARRAY": "loads with more", "BYROW": "", "BYCOL": "", "GROUPBY": "loads with less and more", "PIVOTBY": "",
	}
	asked := 0
	for name, forms := range signatures() {
		least, most := 255, 0
		step := 1
		for _, args := range forms {
			need, all, group := 0, len(args), 0
			for i, a := range args {
				if !a.Optional {
					need++
					if i > 0 && args[i-1].Optional && name != "REDUCE" && name != "SCAN" {
						t.Errorf("%s: %s must be given, after one that need not", name, a.Name)
					}
				}
				if a.Name == "" || strings.ContainsAny(a.Name, "[]*, ") {
					t.Errorf("%s: an argument %q", name, a.Name)
				}
				if a.Repeats {
					group++
					all = 255
				} else if group > 0 {
					t.Errorf("%s: %s stands after those that go on", name, a.Name)
				}
				if a.Repeats && !a.Optional {
					step = group
				}
			}
			least, most = min(least, need), max(most, all)
		}
		if _, ok := other[name]; ok {
			continue
		}
		s := fns[name]
		if s.max >= 0 && most > s.max || s.max < 0 && most != 255 {
			t.Errorf("%s: %d arguments at most, and the engine takes %d", name, most, s.max)
		}
		if l, m, by, ok := formula.ArgCounts(name); ok {
			asked++
			if l != least || m != most || by != step {
				t.Errorf("%s: %d to %d arguments by %d, and Excel takes %d to %d by %d", name, least, most, step, l, m, by)
			}
		} else {
			t.Logf("%s: Excel was not asked", name)
			if s.min != least {
				t.Errorf("%s: %d arguments at least, and the engine wants %d", name, least, s.min)
			}
		}
	}
	if asked < 200 {
		t.Errorf("%d functions compared with Excel", asked)
	}
	if !stdslices.IsSorted(Functions()) || len(Functions()) != len(fns)-len(written) {
		t.Errorf("%d functions listed of %d", len(Functions()), len(fns))
	}
}
