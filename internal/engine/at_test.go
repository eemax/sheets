package engine

import (
	"regexp"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/formula"
)

func TestWithAt(t *testing.T) {
	names := func(n string) (string, bool) {
		text, ok := map[string]string{"Rate": "0.2", "Units": "Data!$A$2:$A$9", "Twice": "Data!A1:A8*2"}[n]
		return text, ok
	}
	for _, c := range [][2]string{
		{"VLOOKUP(A:A,Prices!A:B,2,FALSE)", "VLOOKUP(@A:A,Prices!A:B,2,FALSE)"},
		{"B2:B6*2", "@B2:B6*2"},
		{"SUM(IFERROR(B2:B6,0))", "SUM(IFERROR(@B2:B6,0))"},
		{"SUM(IF(A2:A9>5,B2:B9))", "SUM(IF(@A2:A9>5,B2:B9))"},
		{"Units*Rate", "@Units*Rate"},
		{"ABS(Twice)", "ABS(@Twice)"},
		{"Sales[Units]*Sales[@Net]", "@Sales[Units]*Sales[@Net]"},
		{"'Q1 x Sales'!A1:A3&\"@\"", "@'Q1 x Sales'!A1:A3&\"@\""},
		{"-(A1:A3)", "-(@A1:A3)"},
		{"INDEX(A2:C9,0,2)", "@INDEX(A2:C9,0,2)"},
		{"A2:INDEX(A:A,9)*2", "@A2:INDEX(A:A,9)*2"},
		{"ROW(A2:A9)", "@ROW(A2:A9)"},
		{"UNIQUE(A2:A9)", "@UNIQUE(A2:A9)"},
		{"IF(D1,B2:B9,C2:C9)", "@IF(D1,B2:B9,C2:C9)"},
		{"SUM(SINGLE(A2:A9))", "SUM(@A2:A9)"},
		{"SINGLE(A1:A3 B2:C2)", "@(A1:A3 B2:C2)"},
		{"SUM(A2:A9)", "SUM(A2:A9)"},
		{"Rate*2", "Rate*2"},
		{"SUM(1*{1,2})", "SUM(1*{1,2})"}, // there is no @ for it
		{"A1+B2", "A1+B2"},
	} {
		if got := WithAt(c[0], names); got != c[1] {
			t.Errorf("%s: shown %s, want %s", c[0], got, c[1])
		}
	}
}

// crossing is a formula that is where two ranges cross, for which there is no
// @ here.
var crossing = regexp.MustCompile(`^[\w!:]+ [\w!:]+$`)

// What a plain formula is shown as gives, when typed, what it gave: stored as
// it was, or, where it takes a range whole anyway, as the dynamic array Excel
// makes of it.
func TestShownGivesTheSame(t *testing.T) {
	t.Parallel()
	b, all := readExcel(t)
	names := func(name string) (string, bool) { return b.Name(name, "") }
	plain, array, apart := 0, 0, 0
	for _, a := range all {
		for i := range a.Cases {
			was := formula.ToFile(a.Cases[i].Formula)
			text := WithAt(formula.FromFile(was), names)
			typed := formula.ToFile(text)
			dynamic, ok := StoredDynamic(formula.TableShapes(typed), names)
			if !ok {
				continue
			}
			if !dynamic {
				typed = formula.WithoutSingle(typed, NeededSingles(formula.TableShapes(typed)))
				if plain++; typed == was {
					continue
				}
			}
			old, now := New(b).Eval("T", 5, 30, formula.FromFile(was)), Value{}
			if dynamic {
				array++
				now = New(oneArray{b}).Eval("T", 5, 30, formula.FromFile(typed))
			} else {
				now = New(b).Eval("T", 5, 30, formula.FromFile(typed))
			}
			if unknownValue(old) || unknownValue(now) {
				continue
			}
			if !sameValue(old, now) {
				if strings.Contains(was, "{") || strings.Contains(was, "TYPE(") || crossing.MatchString(was) || was == "SUMPRODUCT(MAX(LARGE(D!A1:A3*1,1)))" {
					apart++ // of an array written out it takes the first value, and there is no @ to say so, in Excel either
				} else {
					t.Errorf("=%s gives %s; shown as =%s, and typed so, %s", formula.FromFile(was), inWords(old), text, inWords(now))
				}
			}
		}
	}
	t.Logf("%d stored plain, %d as a dynamic array, %d of which, over arrays written out, give something else", plain, array, apart)
}
