package cli

import (
	"slices"
	"strings"
	"testing"

	"github.com/spf13/cobra"
	"github.com/spf13/pflag"
)

// Every command says which of its words are places, or stands here among those
// whose words do not tell; and every flag that takes a value says so too, or
// stands here among those that name no cell.
func TestLeadGrammars(t *testing.T) {
	untold := []string{"do", "script", "convert", "undo", "skill"}
	plain := strings.Fields(`append from input author text tip count error prompt size title type name style limit
		preset color zoom gridlines tab scale format output max-rows max-cols rows sample context sort-by order
		since against receipt fail-on eval arg timeout file dir as months to by regex severity rule delimiter summary width`)
	var walk func(c *cobra.Command)
	walk = func(c *cobra.Command) {
		for _, sub := range c.Commands() {
			walk(sub)
		}
		if c.HasSubCommands() || c.Hidden {
			return
		}
		name := strings.Join(strings.Fields(c.CommandPath())[1:], " ")
		g, ok := grammars[name]
		if !ok {
			if !slices.Contains(untold, name) {
				t.Errorf("%s: no line in grammars (lead.go)", name)
			}
			return
		}
		c.LocalFlags().VisitAll(func(f *pflag.Flag) {
			if _, ok := g.flags[f.Name]; !ok && f.NoOptDefVal == "" && f.Value.Type() != "bool" && !slices.Contains(plain, f.Name) {
				t.Errorf("%s --%s: its line in grammars (lead.go) does not say what it is", name, f.Name)
			}
		})
		if f := g.flags; f != nil {
			for n := range f {
				if c.Flags().Lookup(n) == nil {
					t.Errorf("%s has no --%s, of which grammars says what it is", name, n)
				}
			}
		}
	}
	walk((&app{}).root())
}
