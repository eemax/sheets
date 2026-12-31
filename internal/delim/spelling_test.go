package delim

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestCSVSpelling(t *testing.T) {
	f, err := Parse([]byte("Name;Rate;Note\r\n\"say \"\"hi\"\"\";\"1,5000%\";\nX;2\n\n\"a\r\nb\";3"), "data.csv")
	if err != nil {
		t.Fatal(err)
	}
	csv := f.Workbook("Data").CSV
	if csv == nil || !csv.DecimalComma() {
		t.Fatal("missing CSV or decimal convention")
	}
	for _, tc := range []struct {
		r, c       int
		raw, field string
		ok         bool
	}{
		{2, 1, `"say ""hi"""`, `say "hi"`, true},
		{2, 2, `"1,5000%"`, "1,5000%", true},
		{2, 3, "", "", true},
		{3, 3, "", "", false},
		{4, 1, "", "", false},
		{5, 1, "\"a\r\nb\"", "a\nb", true},
		{0, 1, "", "", false},
		{1, 0, "", "", false},
		{6, 1, "", "", false},
	} {
		if raw, field, ok := csv.Spelling(tc.r, tc.c); raw != tc.raw || field != tc.field || ok != tc.ok {
			t.Errorf("%+v: got %q %q %t", tc, raw, field, ok)
		}
	}
}

// Simulate a writer that shortened a number. Reading the emitted bytes as
// cells cannot by itself tell that the last decimal digit changed.
func TestReadBackChecksSpelling(t *testing.T) {
	const was = "Rate,Qty\n0.123456789123456789%,1\n"
	f, err := Parse([]byte(was), "data.csv")
	if err != nil {
		t.Fatal(err)
	}
	wb := f.Editing("data")
	w := &writer{d: f.Dialect, sep: ",", nl: "\n", cols: 2, value: func(r, c int) (grid.Cell, grid.Format, error) {
		v := wb.Sheets[0].Get(r, c)
		if r == 2 && c == 2 {
			v.Num = 7
		}
		return v, wb.FormatOf(&v), nil
	}}
	if err := w.over(2, &Origin{File: f, Rows: f.Trail().Rows}); err != nil {
		t.Fatal(err)
	}
	for _, rate := range []string{"0.123456789123456781%", `"0.123456789123456789%"`} {
		if f.Dialect.Value(strings.Trim(rate, `"`)).Num != wb.Sheets[0].Get(2, 1).Num {
			t.Fatal("not testing two spellings of one value")
		}
		w.out = []byte("Rate,Qty\n" + rate + ",7\n")
		if out, _, err := w.readBack(2); err == nil || out != nil || !strings.Contains(err.Error(), "A2") {
			t.Errorf("wrote %q (%v)", out, err)
		}
	}
}

func TestNoRepairOfUneditedCSVFields(t *testing.T) {
	f, err := Parse([]byte("Key;Rate\nA;1,50\nB;2,345\n"), "data.csv")
	if err != nil {
		t.Fatal(err)
	}
	wb := f.Editing("data")
	// Removing the only evidence for the decimal mark would turn 2,345
	// into 2345. Do not rewrite it to 2,3450 to make the edit work.
	b, _, err := Encode(3, 2, func(r, c int) (grid.Cell, grid.Format, error) {
		if r == 2 && c == 2 {
			return grid.Cell{}, grid.Format{}, nil
		}
		x := wb.Sheets[0].Get(r, c)
		return x, wb.FormatOf(&x), nil
	}, f.Dialect, &Origin{File: f, Rows: f.Trail().Rows}, false)
	if err == nil || b != nil || !strings.Contains(err.Error(), "B3") {
		t.Errorf("wrote %q (%v)", b, err)
	}
}

func TestNoWritingBrokenUTF16(t *testing.T) {
	f, err := Parse([]byte("\xff\xfea\x00,\x00b"), "data.csv")
	if err != nil {
		t.Fatal(err)
	}
	if b, _, err := Encode(1, 2, nil, f.Dialect, &Origin{File: f}, false); err == nil || b != nil || !strings.Contains(err.Error(), "broken") {
		t.Errorf("wrote %q (%v)", b, err)
	}
}
