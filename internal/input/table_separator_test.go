package input

import (
	"reflect"
	"strings"
	"testing"
)

func TestAutoSeparatorNeedsCSV(t *testing.T) {
	for _, first := range []string{"sep=1", "Sep=x", "SEP=;", "sep=§"} {
		for _, end := range []string{"", "\r\n"} {
			rows, _, err := Table(strings.NewReader(first+end), "auto", false)
			if err != nil || len(rows) != 1 || len(rows[0]) != 1 || rows[0][0].Text != first {
				t.Errorf("%q: got %v (%v)", first+end, rows, err)
			}
		}
	}
	data := []byte("sep=1\nitem1price\n")
	for format, want := range map[string][][]string{
		"auto": {{"sep=1"}, {"item1price"}},
		"csv":  {{"item", "price"}},
	} {
		if got, _, err := Records(data, format, false); err != nil || !reflect.DeepEqual(got, want) {
			t.Errorf("%s: got %v (%v), want %v", format, got, err, want)
		}
	}
}
