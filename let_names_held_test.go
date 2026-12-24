package sheets

import (
	"fmt"
	"strings"
	"testing"
)

// The same history with names of LET that read as columns and with long ones: what the
// package says of it, and of it with a change taken out, is the same, and no mark of
// a name shows.
func TestLetNamesHeld(t *testing.T) {
	const book = "write S!A1 <<END\nname\tprice\nd\t4\na\t1\nc\t3\ne\t5\nb\t2\nEND\n"
	for _, c := range []struct{ name, first, last string }{
		{"left empty", "rows delete S!4", "set S!C2:C5 =LET(@s,B2,@s*2)"},
		{"block", "rows delete S!4", "write S!C1 <<END\ntwice\n=LET(@s,B{r},@s*2)\n=LET(@s,B{r},@s*2)\n=LET(@s,B{r},@s*2)\n=LET(@s,B{r},@s*2)\nEND"},
		{"below reads", "rows insert S!3", "set S!C2:C7 =LET(@s,B2,@e,B3,SUM(@s:@e))"},
		{"set r", "rows delete S!4", "set S!C2:C5 =LET(@s,B{r},@s*2)"},
		{"set r below", "rows insert S!8", "set S!C2:C6 =LET(@s,B{r},@s*2)"},
		{"set r cols", "cols insert S!A", "set S!D2:D6 =LET(@s,C{r},@s*2)"},
		{"fill r", "cols insert S!A", "fill S!D2:D6 =LET(@s,C{r},@s*2)"},
		{"append r", "cols insert S!C", "write S --append <<END\nz\t9\t\t=LET(@s,B{r},@s*2)\nEND"},
		{"cells", "rows delete S!4", "set S!C2 =LET(@s,B2,@s*2) S!C3 =LET(@s,B3,@s*2) S!C5 =LET(@s,B5,@s*2)"},
		{"validate", "rows insert S!3", "validate S!B2:B7 formula =LET(@s,B2,@s>0)"},
		{"append rows", "rows delete S!4", "write S --append <<END\nz\t9\t=LET(@s,B{r},@s*2)\nEND"},
		{"append rows 2", "rows insert S!3", "write S --append <<END\nz\t9\t=LET(@s,B{r},@s*2)\ny\t8\t=LET(@s,B{r},@s*2)\nEND"},
		{"two between", "rows delete S!3:4", "set S!C2:C4 =LET(@s,B2,@s*2)"},
		{"cond", "rows insert S!3", "cond S!A2:B7 =LET(@s,$B2,@s>2) bold"},
		{"sort after", "set S!C2:C6 =LET(@s,B2,@s*2)", "sort S!A2:C6 B"},
		{"sort before", "sort S!A2:B6 B", "set S!C2:C6 =LET(@s,B2,@s*2)"},
		{"cut", "set S!C2:C6 =LET(@s,B2,@s*2)", "move S!A1:C6 S!E3"},
		{"cols", "cols insert S!A", "set S!D2:D6 =LET(@s,C2,@e,C3,SUM(@s:@e))"},
		{"copy", "rows insert S!3", "copy S!B2 S!D2:D7"},
		{"fill", "rows delete S!3", "fill S!C2:C5 =LET(@s,B2,@s*2)"},
		{"called", "rows delete S!4", "set S!C2:C5 =LET(@s,LAMBDA(@e,@e*2),@s(B2))"},
		{"called, sorted", "set S!C2:C6 =LET(@s,LAMBDA(@e,SUM(@e:B3)),@s(B2))", "sort S!A2:C6 B"},
		{"append", "set S!C2:C6 =LET(@s,B2,@s*2)", "write S --append <<END\nz\t9\t=LET(@s,B{r},@s*2)\nEND"},
	} {
		var said [3]string
		pairs := [][2]string{{"s", "e"}, {"a1", "k2"}, {"s_long", "e_long"}}
		for i, names := range pairs {
			put := strings.NewReplacer("@s", names[0], "@e", names[1])
			w, err := New("S.xlsx")
			if err != nil {
				t.Fatal(err)
			}
			h := then(t, NewHistory(w), book)
			h = then(t, then(t, NewHistory(h.Now()), put.Replace(c.first)), put.Replace(c.last))
			var b strings.Builder
			say := func(what string, h *History) {
				for _, ch := range h.Changes() {
					if ch == nil {
						continue
					}
					fmt.Fprintf(&b, "%s: %v\n", what, ch.Commands)
					for _, x := range ch.Cells() {
						fmt.Fprintf(&b, "  %v<-%v %q %v\n", x.Place, x.Was, x.After.Formula, x.After.String())
					}
					for _, f := range ch.leftEmpty() {
						fmt.Fprintf(&b, "  empty %v\n", f)
					}
				}
			}
			say("made", h)
			for k := range 2 {
				out, err := h.Without(k)
				if err != nil {
					fmt.Fprintf(&b, "without %d: %v\n", k, err)
					continue
				}
				say(fmt.Sprint("without ", k), out)
			}
			said[i] = b.String()
			if strings.Contains(said[i], "_xl") {
				t.Errorf("%s: a mark shows:\n%s", c.name, said[i])
			}
		}
		for i, names := range pairs[:2] {
			if long := strings.NewReplacer("s_long", names[0], "e_long", names[1]).Replace(said[2]); said[i] != long {
				t.Errorf("== %s: with short names\n%s\nwith long ones\n%s", c.name, said[i], long)
			}
		}
	}
}
