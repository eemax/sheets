package xlsx

import (
	"bytes"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/input"
)

func TestUnusedLinkValues(t *testing.T) {
	data := linkedParts(t, map[string]string{"A1": "=[1]Rates!A3|\"apple\""}, "")
	data = patchZip(t, data, "xl/workbook.xml", func(s string) string {
		return strings.Replace(s, `<definedName name="Euro">[1]Rates!$A$2</definedName>`, "", 1)
	})
	bothEditors(t, func(t *testing.T) {
		check := func(b []byte, want bool) {
			t.Helper()
			o, err := openPackage(b)
			must(t, err)
			for k := range o.p.files {
				b, err := o.p.raw(k)
				must(t, err)
				if bytes.Contains(b, []byte("apple")) && !want {
					t.Errorf("old value in %s", k)
				}
				if k == "xl/externallinks/externallink2.xml" && want && !bytes.Contains(b, []byte("apple")) {
					t.Error("lost live cache")
				}
			}
		}
		live, _, err := Guard(data, editedBy(t, data, awayFrom))
		must(t, err)
		check(live, true)
		after := editedBy(t, live, func(e fixEditor) error { return e.Set("S", 1, 1, input.Parse("1", false)) })
		out, _, err := Guard(live, after)
		must(t, err)
		check(out, false)
	})
}
