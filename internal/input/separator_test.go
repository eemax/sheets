package input

import (
	"reflect"
	"strings"
	"testing"
)

func TestSeparatorInput(t *testing.T) {
	for _, format := range []string{"auto", "csv"} {
		for _, sep := range []string{";", ",", "|", "\t", "§"} {
			s := "\ufeffSEP=" + sep + "\r\nKey" + sep + "Amount\n\"a" + sep + "b\"" + sep + "5\n"
			want := [][]string{{"Key", "Amount"}, {"a" + sep + "b", "5"}}
			if rows, _, err := Records([]byte(s), format, false); err != nil || !reflect.DeepEqual(rows, want) {
				t.Errorf("%q: %v (%v)", s, rows, err)
			}
			if rows, _, err := Table(strings.NewReader(s), format, false); err != nil || len(rows) != 2 || rows[1][1].Num != 5 {
				t.Errorf("%q: %v (%v)", s, rows, err)
			}
			if _, _, err := Records([]byte(s+"\"oops"), format, false); err == nil || !strings.Contains(err.Error(), "line 4") {
				t.Errorf("quote not on physical line 4: %v", err)
			}
		}
	}
	rows := [][]string{{"sep=", ""}, {"A", "B"}}
	if got, _, err := Records(CSV(rows), "csv", false); err != nil || !reflect.DeepEqual(got, rows) {
		t.Errorf("lost a row: %v (%v)", got, err)
	}
}
