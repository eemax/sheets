package excel

import (
	"os"
	"path/filepath"
	"testing"
)

// TestBrokenKnowsRefusals: Broken says of a file what both Excels said of it,
// for each line of Refusals and for whole workbooks they were given
// (testdata/refused and testdata/opened), which hold a sheets file with a
// #SPILL! as sheets stores it, the same with Excel's own metadata behind it,
// with #CALC! alone, and with #VALUE! or nothing in its place.
func TestBrokenKnowsRefusals(t *testing.T) {
	for _, r := range Refusals {
		if why := Broken(r.Book()); (why != "") != r.Refused {
			t.Errorf("%s: Excel refuses it: %v; Broken says %q", r, r.Refused, why)
		}
	}
	for folder, refused := range map[string]bool{"refused": true, "opened": false} {
		files, _ := filepath.Glob(filepath.Join("testdata", folder, "*.xlsx"))
		if len(files) < 2 {
			t.Errorf("%d files in testdata/%s", len(files), folder)
		}
		for _, f := range files {
			b, err := os.ReadFile(f)
			if err != nil {
				t.Fatal(err)
			}
			if why := Broken(b); (why != "") != refused {
				t.Errorf("%s: %q", f, why)
			}
		}
	}
}

func TestUnloadable(t *testing.T) {
	for f, want := range map[string]bool{
		`"1E308"&A1`:                        false,
		`'1E308'!A1`:                        false,
		`A1E308`:                            false, // no number
		`1e+308`:                            true,
		`IF(SUMIF(A1:A3,MAX(1,2),)>0,1,2)`:  true,
		`SUMIF(A1:A3,{1,2},B1:B3)`:          false,
		`SUMIF(A1:A3,",",B1:B3)`:            false,
		`MYSUMIF(A1,1,)`:                    false,
		`SORTBY(A1:A3,A1:A3, ,B1:B3)`:       true,
		`SUM(SUMIF(A1:A3,1),SUMIF(A1,1, ))`: true,
	} {
		if got := unloadable(f) != ""; got != want {
			t.Errorf("=%s: %v, want %v", f, got, want)
		}
	}
}
