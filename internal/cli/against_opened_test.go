package cli

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/xlsx"
)

// A protected range that takes in more of a locked sheet is told, whatever its name, and one
// that rows put in made longer is not.
func TestAgainstOpenedRanges(t *testing.T) {
	ranges := func(list ...string) (out []xlsx.Feature) {
		for i, where := range list {
			out = append(out, xlsx.Feature{Kind: xlsx.FeatureProtected, Sheet: "S", Where: where, What: "In" + strings.Repeat("x", i)})
		}
		return out
	}
	inserted := func(_, ref string) string { return strings.ReplaceAll(ref, "5", "7") }
	for _, c := range []struct {
		was, now []xlsx.Feature
		shift    shiftFunc
		opened   string
	}{
		{ranges("D1:D5"), ranges("D1:D9"), nil, "D6:D9"},
		{ranges("D1:D5"), ranges("D1:D5", "A1:B2"), nil, "A1:B2"},
		{ranges("D1:D5"), ranges("D1:D3 D4:D5"), nil, ""},
		{ranges("D1:D5"), ranges("D1:D3"), nil, ""},
		{ranges("D1:D5"), ranges("D1:D7"), inserted, ""},
		{nil, ranges("D1:D3"), nil, "D1:D3"},
	} {
		_, changed := compareFeatures(c.was, c.now, nil, nil, c.shift)
		if (len(changed) > 0) != (c.opened != "") || len(changed) > 0 && !strings.HasPrefix(changed[0].Before, c.opened+" in no") {
			t.Errorf("%v → %v: %+v, want %q", c.was, c.now, changed, c.opened)
		}
	}
}
