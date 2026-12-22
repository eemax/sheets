package engine

import (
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

// What a plain formula is shown as is stored, when typed, as it was.
func TestShownIsStoredTheSame(t *testing.T) {
	b, all := readExcel(t)
	names := func(name string) (string, bool) { return b.Name(name, "") }
	shown, none := 0, 0
	for _, a := range all {
		for i := range a.Cases {
			was := formula.ToFile(a.Cases[i].Formula)
			dynamic, ok := StoredDynamic(formula.TableShapes(was), names)
			if !ok {
				continue
			}
			text := WithAt(formula.FromFile(was), names)
			typed := formula.ToFile(text)
			still, ok := StoredDynamic(formula.TableShapes(typed), names)
			if text == formula.FromFile(was) {
				if dynamic {
					none++
				}
				continue
			}
			shown++
			if stored := formula.WithoutSingle(typed, NeededSingles(formula.TableShapes(typed))); !ok || still || stored != formula.ToFile(formula.FromFile(was)) {
				if formula.ShowAt(formula.FromFile(was)) != text {
					t.Errorf("=%s is shown as =%s, which is stored as =%s (dynamic: %v)", was, text, stored, still)
				}
			}
		}
	}
	t.Logf("%d shown with an @, %d have no @ for what they do", shown, none)
}
