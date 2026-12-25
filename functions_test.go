package sheets

import (
	"slices"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/engine"
)

// Functions has what the engine has, no more and no less (its own test holds the
// engine's list to the functions it computes with), and a formula that calls one is
// not refused as a function sheets has not.
func TestFunctions(t *testing.T) {
	var names []string
	calls := map[string]string{"CUBEVALUE": `CUBEVALUE("x",1)`, "WEBSERVICE": `WEBSERVICE("x")`}
	for _, f := range Functions() {
		names = append(names, f.Name)
		if len(f.Forms) == 0 {
			t.Errorf("%s has no arguments told, not even none", f.Name)
		}
		for i := range f.Forms {
			if s := f.Form(i); !strings.HasPrefix(s, f.Name+"(") || !strings.HasSuffix(s, ")") {
				t.Errorf("%s: %s", f.Name, s)
			}
		}
	}
	for _, f := range Functions() {
		var args []string
		for _, a := range f.Forms[0] {
			if !a.Optional {
				args = append(args, "1")
			}
		}
		calls[f.Name] = f.Name + "(" + strings.Join(args, ",") + ")"
	}
	if !slices.Equal(names, engine.Functions()) {
		t.Error("not the engine's list")
	}
	b, err := New("F.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	tried := 0
	for f, call := range calls {
		c, err := b.Run(Cmd("set", "A1", "="+call))
		if err != nil {
			continue // Excel takes no such call (LET(1,1,1)): refused as it is typed
		}
		tried++
		why, _ := c.After.Why(Place{c.After.Sheets()[0], 1, 1})
		if has := slices.Contains(names, f); has == strings.Contains(why, "is not supported") {
			t.Errorf("%s: listed %v, and a formula with it: %q", f, has, why)
		}
	}
	if tried < len(names)*3/4 {
		t.Errorf("only %d of %d calls were taken", tried, len(names))
	}
}
