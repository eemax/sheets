package input

import (
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestTimestampWithOffsetIsText(t *testing.T) {
	for _, s := range []string{
		"2025-03-20T00:30:00+07:00", "2025-03-20T00:30:00-04:00",
		"2025-03-20 00:30+07:00", "2025-03-20T00:30:00+0000",
		"2025-03-20T00:30Z", " 2025-03-20T00:30:00.123456789Z ",
	} {
		for _, v := range []Value{Parse(s, false), FromJSON(s, false)} {
			if v.Kind != grid.Text || v.Text != s || !v.Offset {
				t.Errorf("%q became %+v", s, v)
			}
		}
	}
	for _, s := range []string{"2025-03-20T00:30:00", "2025-03-20 00:30", "2025-03-20T00:30:00.123456789"} {
		if v := Parse(s, false); v.Kind != grid.Number || v.Fmt.Kind != grid.DateTime {
			t.Errorf("%q became %+v", s, v)
		}
	}
}
