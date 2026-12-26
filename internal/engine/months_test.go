package engine

import (
	"strings"
	"testing"
)

// TestMayBeMonth: names of months as people write them, in the languages Excel is most
// used in and in some it seldom is; and codes that are a month nowhere.
func TestMayBeMonth(t *testing.T) {
	for _, line := range []string{
		"jan feb mar apr may jun jul aug sep sept oct nov dec january february september",
		"januar februar märz mrz mär mai juni juli okt dez dezember",
		"janv févr mars avr juin juil août déc décembre fevrier",
		"ene feb abr ago set dic enero diciembre setiembre",
		"gen mag giu lug ott gennaio dicembre", "jan fev abr mai ago set out dez março",
		"maj augusti maalis tammikuu tammi joulukuu", "mrt mei maart", "sty lut kwi cze lip sie wrz paź lis gru października",
		"led úno bře srp zář říj pro července", "янв фев мар апр мая июн июл авг сен окт ноя дек января",
		"січ лют бер кві тра чер лип сер вер жов лис гру", "oca şub nis haz tem ağu eyl eki kas ara ağustos",
		"ιαν φεβ μαρ απρ μαΐ ιουν ιουλ αυγ σεπ οκτ νοε δεκ", "ינואר מרץ דצמבר", "يناير فبراير مارس ديسمبر محرم رمضان",
		"มกราคม ธันวาคม", "tháng thg", "sij velj ožu tra svi lip srp kol ruj lis stu pro", "ogos disember agustus",
	} {
		for _, w := range strings.Fields(line) {
			if w = strings.ToLower(w); !mayBeMonth(w) {
				t.Errorf("%q may be a month", w)
			}
		}
	}
	for _, w := range strings.Fields("qqq sku inv xyz abc ref art batch item part prod order usd cust dept rev sec room test aaa zzz") {
		if mayBeMonth(w) {
			t.Errorf("%q is a month in no language", w)
		}
	}
}

// TestUnrelatedCode: a code that no language reads as a date leaves the results of a
// criterion known, whatever stands beside it; one that some language reads so does not.
func TestUnrelatedCode(t *testing.T) {
	for _, c := range []struct{ code, want string }{
		{"QQQ-04", "1"}, {"SKU 4", "1"}, {"Item 04-2024", "1"}, {"INV/4/24", "1"},
		{"SET-04", ""}, {"Mrz 4", ""}, {"янв 4", ""}, {"4-Jan", ""}, {"04/01", ""},
	} {
		b := newBook(map[string]any{"A1": "005-2031", "A2": c.code, "A3": "45295", "B1": 1, "B2": 2, "B3": 1})
		for _, f := range []string{
			`COUNTIF(A1:A3,"45295")`, `SUMIF(A1:A3,"45295",B1:B3)`, `COUNTIFS(A1:A3,"45295",B1:B3,1)`, `SUMIFS(B1:B3,A1:A3,45295)`, `AVERAGEIF(A1:A3,45295,B1:B3)`, `MAXIFS(B1:B3,A1:A3,"45295")`,
		} {
			want := c.want
			got := show(New(b).Eval("Sheet1", 9, 9, f))
			if want == "" && strings.HasPrefix(got, "unknown: ") && strings.Contains(got, "language setting") || got == want {
				continue
			}
			t.Errorf("%s beside %s: got %s, want %s", f, c.code, got, want)
		}
	}
}
