package engine

import (
	"fmt"
	"reflect"
	"sync"
	"testing"
)

var someCodes = []string{"0.00", "#,##0.00;(#,##0.00)", `_("$"* #,##0.00_);[Red]_("$"* (#,##0.00)`, "yyyy-mm-dd hh:mm:ss", "[h]:mm", "0.0%", "0.00E+00", "# ??/??", "[>1000]0.0,\"k\";0", "@", "General", "0;;", "mmm-yy AM/PM", "\"open", "0h"}

// TestFormatsKept shows numbers with formats kept, from many goroutines at
// once: each as a format parsed for it alone shows it, and none changes what
// is kept.
func TestFormatsKept(t *testing.T) {
	values := []float64{0, 1, -1, 0.5, -1234.567, 45000.75, 1e10, -3e-7}
	want := map[string]string{}
	for _, c := range someCodes {
		for _, v := range values {
			clear(formats.byCode)
			want[fmt.Sprint(c, v)] = FormatNumber(v, c, false)
		}
	}
	var wg sync.WaitGroup
	for g := range 8 {
		wg.Add(1)
		go func() {
			defer wg.Done()
			for i := range 3000 {
				c, v := someCodes[(i+g)%len(someCodes)], values[i%len(values)]
				if got := FormatNumber(v, c, false); got != want[fmt.Sprint(c, v)] {
					t.Errorf("%g as %s: %q, alone %q", v, c, got, want[fmt.Sprint(c, v)])
					return
				}
				FormatNumber(v, fmt.Sprintf("0.0\"%d\"", i), false) // codes made up fill it over
			}
		}()
	}
	wg.Wait()
	if n := len(formats.byCode); n > maxFormats {
		t.Errorf("%d formats kept, over %d", n, maxFormats)
	}
	for _, c := range someCodes {
		f := formatOf(c)
		for _, v := range values {
			FormatNumber(v, c, true)
			DatePartsOf(v, c)
			textOfText("x", c)
		}
		if !reflect.DeepEqual(f, parseFormat(c)) {
			t.Errorf("showing numbers as %s changed the format kept", c)
		}
	}
}

func BenchmarkFormatNumber(b *testing.B) {
	for _, c := range []string{"0.00", "#,##0.00;(#,##0.00)", "yyyy-mm-dd"} {
		b.Run(c, func(b *testing.B) {
			b.ReportAllocs()
			for i := range b.N {
				FormatNumber(float64(i)*1.25, c, false)
			}
		})
	}
}
