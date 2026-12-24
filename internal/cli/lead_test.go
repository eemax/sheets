package cli

import (
	"slices"
	"testing"
)

// Every command there is can be made again by its words, with every flag it has, or
// is among those that cannot: a new one is not made again until someone says how.
func TestGrammars(t *testing.T) {
	seen := map[string]bool{}
	for _, c := range Commands() {
		seen[c.Name] = true
		g, ok := grammars[c.Name]
		if ok == slices.Contains(notLed, c.Name) {
			t.Errorf("%s has to be in grammars, or in notLed", c.Name)
		}
		for _, f := range c.Flags {
			if _, known := g.flag(f); ok && !known {
				t.Errorf("%s --%s is not in grammars: what its value is", c.Name, f)
			}
		}
	}
	for name := range grammars {
		if !seen[name] && name != "help" {
			t.Errorf("%s is in grammars, and is no command", name)
		}
	}
}
