package formula

import (
	"os"
	"strings"
	"testing"
)

// typedOnly are formulas Excel does not let a person type and opens in a file
// (scripts/oracle/excel's Refusals has them too): Loadable lets them by. So
// it does a text above 255 characters and calls 64 and 65 deep.
var typedOnly = map[string]bool{"LET(x,1)": true, "LET(x,1,y,2)": true,
	"Nope[x]": true}

// TestLoadableIsExcels holds Loadable to every answer of desktop Excel: it
// refuses nothing Excel took.
func TestLoadableIsExcels(t *testing.T) {
	b, err := os.ReadFile("testdata/excel_loads.txt")
	if err != nil {
		t.Fatal(err)
	}
	asked, refused := 0, 0
	for _, l := range strings.Split(string(b), "\n") {
		answer, f, ok := strings.Cut(l, "\t")
		if !ok {
			continue
		}
		asked++
		err := Loadable(ToFile(f))
		switch {
		case answer == "kept" && err != nil:
			t.Errorf("Excel takes =%s, and it is refused: %v", f, err)
		case answer == "refused" && err == nil && Check(f) == nil && !typedOnly[f] && len(f) < 250:
			t.Errorf("Excel does not take =%s, and it passes", f)
		case answer == "refused" && err != nil:
			refused++
			if typedOnly[f] {
				t.Errorf("=%s is refused now: take it off the list", f)
			}
		}
	}
	if asked < 3000 {
		t.Errorf("only %d answers", asked)
	}
	t.Logf("%d formulas asked, %d of them refused by both", asked, refused)
}

// What a function Excel does not know, an add-in's, a LAMBDA's name or a
// workbook's own name is given is not sheets' to judge.
func TestLoadablePasses(t *testing.T) {
	for _, f := range []string{
		"NOPE(1,2,3,4,5)", "NOPE(1)", "NOPE()", "MyLambda({1,2},,3)", "_xll.ADDIN.FUNC(1,,{1,2})", "_xlfn.FUTURE.THING(1)",
		"Sheet1!ROUND(1)", "[1]!ROUND(1)", "Rate*2", "ROUND", "'ROUND(1)'!A1", `"ROUND(1)"`, "Sales[ROUND(1)]", "LET(ROUND,1,ROUND+1)",
		"_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(1)", "_xlfn.LET(_xlpm.rate,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.rate(5))",
		"SUM(A1:A3 A2:A5)", "SUMIF(A1:INDEX(A:A,3),1)", "COUNTIF(OFFSET(A1,0,0,3),1)",
		"COUNTIF(Rate,1)", "COUNTIF(T[a],1)", "COUNTIF((A1:A3),1)", "RANK(1,A1:A3)", "SUM(,1)", "IF(A1,,2)",
		"COUNTIF(IF(TRUE,A1:A3),1)", "COUNTIF(CHOOSE(1,A1:A3,B1:B3),1)", "ROUND(A1,0)", "-1", "+A1", "9.99E+307",
		"A1 <> 2", "A1< >2", "A1>=-1", "-(A1)", "- - A1", "A1%", "50%*A1", "(A1)(1)", "LAMBDA(x,x)(1,2)", "A1:A3 A2", "(A1,B1)", "A1,B1", "SUM((A1,B1),1)",
		"1:3", "$1:$3 A:A", "Sheet1!1:3", "'1 2'!A1", "2026!A1", "Jan:Mar!A1", "[1]Sheet1!$A$1", "Sheet1!#REF!", "#REF!A1", "A1#", "@A1", "SINGLE(A1)", "{1,-2;+3,TRUE}",
		"INDEX(A:A,1):INDEX(A:A,3)", "A1:INDEX(A:A,3)", "COUNTIF(INDEX(A:A,1):A3,1)", "COUNTIF((A1),1)", "COUNTIF(ABS,1)", "COUNTIF(XLOOKUP(1,A1:A3,B1:B3),1)",
		"SUM(1,\n 2)", "T[[#This Row],[a b]]*2", "T[a] T[b]", "\"a\"&\"b\"", "Rate Rate2", "SUMIFS(A:A,B:B,-1,C:C,\">\"&1)", "IFERROR(,)", "A0", "$AB$10", "A$100", "NAME_0", "1E-5+2E+3",
	} {
		if err := Loadable(f); err != nil {
			t.Errorf("=%s: %v", f, err)
		}
	}
}

func TestLoadableSaysWhy(t *testing.T) {
	for f, want := range map[string]string{
		`SUMIF(A2:A4,"b",)`:               "SUMIF's third argument is empty, which Excel does not take there: give it, or leave out its comma",
		"ROUND(B2)":                       "ROUND takes 2 arguments, not 1",
		"COUNTIF(B2:B4*1,2)":              "COUNTIF's first argument must be cells (a reference), not the result of a calculation",
		"COUNTIF({1,2},2)":                "COUNTIF's first argument must be cells (a reference), not an array",
		"1E308*10":                        "the number 1E308 is above 9.99999999999999E+307, the largest a formula can hold",
		"IF(A1=#SPILL!,1,2)":              "#SPILL! cannot be written into a formula: test for it with ISERROR or ERROR.TYPE",
		"SUM({1,2;3})":                    "{1,2;3}: the rows of an array constant must be of one length",
		"SUM(A1,ROUND(MAX(1,2)))":         "ROUND takes 2 arguments, not 1",
		"_xlfn.XLOOKUP(1,A1:A3)":          "XLOOKUP takes 3 to 6 arguments, not 2",
		"COUNTIF(INT(A1:A3),1)":           "COUNTIF's first argument must be cells (a reference), not what a function calculates",
		"A1=>2":                           "nothing stands before the operator >",
		"SUM(A1;A2)":                      "a comma stands between arguments, not a semicolon",
		"A1 2":                            "two values follow each other with no operator or comma between them",
		"SUM(A1*)":                        "nothing stands after its last operator",
		"ABS(A1,A2)":                      "ABS takes 1 argument, not 2",
		"_xlfn.SORTBY(A1:A3,B1:B3,1,C:C)": "SORTBY takes 2, 3, 5 or 7 arguments, not 4",
		"SUM(1,":                          "a parenthesis is not closed",
		"SUM(1))":                         "it closes a parenthesis that none opens",
		"SUM((1,2))":                      "a comma outside a function's parentheses joins cells, not values",
		"SUMIFS(A1:A3,B1:B3,1,C:C)":       "SUMIFS takes 3, 5, 7 or more arguments, two at a time, not 4",
	} {
		err := Loadable(f)
		if err == nil || err.Error() != want {
			t.Errorf("=%s: %v, want %s", f, err, want)
		}
	}
}

// A trimmed reference stored as typed: desktop Excel called a file with one in a
// dropdown damaged (2026-12-23).
func TestLoadableTrimmed(t *testing.T) {
	for _, f := range []string{"$A$2:.$A$9", "D!$A$2:.$A$9", "SUM(A2.:A9)", "SUM(A2.:.A9)", "SUM(D!B:.B)"} {
		if Loadable(f) == nil {
			t.Errorf("=%s passes as stored", f)
		}
		if err := Loadable(ToFile(f)); err != nil {
			t.Errorf("=%s: %v", ToFile(f), err)
		}
	}
	for _, f := range []string{"SUM(A2:A9)", "x.y+1", "SUM(1.5,.5)", "SUM(A1:INDEX(A:A,3))", "a.b:c.d"} {
		if err := Loadable(f); err != nil {
			t.Errorf("=%s: %v", f, err)
		}
	}
}

func TestMissingOperandsAndBadNumbers(t *testing.T) {
	for _, f := range []string{"2kg", "1+1x", "3rd", "1e", "10USD+1", "1E+", "0x1p4", "2_000", "#", "%", "(,)", "A1##", "~", "?", "!", "(A1,)", "(,B1)", "A1+%", "1e5km", "2.3.4", "2kg(A1)"} {
		if Check(f) == nil || Loadable(f) == nil {
			t.Errorf("accepted =%s", f)
		}
	}
	for _, f := range []string{"SUM(,1)", "1E-3", ".5", "2026!A1", "A1#", "#N/A/2", "LET(x?,5,x?+1)", "=NOPE(1)"} {
		if err := Check(f); err != nil {
			t.Errorf("%s: %v", f, err)
		}
	}
}

// A formula already in a file can reach rewriting even if entering it
// would be refused. Exercise both sides of that boundary on broken input.
func FuzzFormulaInput(f *testing.F) {
	for _, s := range []string{"@", "@@", "1+@", "@A1:", "@   ", "@'Sheet 1'!A1", "@SUM(", "#", "=@[1]Sheet!A1", "LET(x?,5,x?+1)"} {
		f.Add(s)
	}
	f.Fuzz(func(t *testing.T, s string) {
		if len(s) > 8192 {
			t.Skip()
		}
		Check(s)
		Loadable(s)
		stored := ToFile(s)
		Loadable(stored)
		Shown(stored)
		Shift(s, 1, 1)
	})
}

func TestReferenceSyntax(t *testing.T) {
	for _, f := range []string{
		":A1", "A1::B2", "A1: :B2", "SUM(:A1)", "A1:+B1", "A1:*B1", `A1:"a"`, `"a":A1`, "{1}:A1", "A1:{2}", "A1%:B1",
		"S!:A1", "!A1", "SUM(S!,A1)", "a!b!c", "'a'!b!c", "S!!A1", "'S'A1", "'S'", `S!"a"`, "S!(A1)", "(S)!B1", "S!+A1",
		"SUM(A1)B", "SUM(A1)SUM(B1)", "(A1)B1", "T[Col]B1", "(A1)'B'!A1", "A1#B1", "A1@B1", "A1$", "$", "A$", "$1", "A$$1", "A1$2", "€",
	} {
		if err := Check(f); err == nil {
			t.Errorf("Check accepted =%s", f)
		}
		if err := Loadable(f); err == nil {
			t.Errorf("Loadable accepted =%s", f)
		}
	}
	for _, f := range []string{
		"A1:B1:A1", "Jan:Mar!A1", "SUM('S 1:S 3'!A1)", "'O''Brien'!$A$1", "S!A1:S!B1", "S!1:3", "$1 : $3", "S!$A : $C", "2026!B1",
		"SUM(A1:A3 B2:C4)", "(A1:B1) (A1:A2)", "A1:B2 INDEX(B:B,2)", "LAMBDA(x,x)(1)", "Sheet1!ROUND(1)",
		"T[Col] T[Row]", "[1]!Sales[Units]", "[1]Sheet1!$A$1", "[1]!Rate", "'Other book'!Sales[Units]", "#REF!Rate", "#REF!$A$1", "S!#REF!",
		// A1§ passes both CheckName and excelize.SetDefinedName: a name
		// the calculator cannot read is not evidence of a damaged file.
		"A1..B1", "LET(x?,5,x?+1)", "a€b", "A1§", "År!D2", "売上!A1", "A1 + $B$2",
	} {
		if err := Check(f); err != nil {
			t.Errorf("=%s: %v", f, err)
		}
	}
}
