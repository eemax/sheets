package cli

import (
	"slices"
	"testing"
)

// TestEveryCommandClaims: each command says whether it may save the file it is given.
// That none saves without a claim every other test holds (see unclaimed).
func TestEveryCommandClaims(t *testing.T) {
	var all []string
	for _, c := range (&app{}).root().Commands() {
		if !c.HasSubCommands() {
			all = append(all, wordsOf(c))
		}
		if c.Runnable() && c.HasSubCommands() {
			t.Errorf("%s runs, and has commands under it", c.Name())
		}
		for _, s := range c.Commands() {
			all = append(all, wordsOf(s))
		}
	}
	for _, name := range all {
		if writes[name] == nil {
			t.Errorf("%s: say in writes whether it may save its file", name)
		}
	}
	for name := range writes {
		if !slices.Contains(all, name) {
			t.Errorf("there is no command %s", name)
		}
	}
}

func init() { unclaimed = func(path string) { panic("saved without a claim: " + path) } }
