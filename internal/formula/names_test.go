package formula

import (
	"strings"
	"testing"
)

// What Excel itself accepted and refused as a name, asked through Graph on
// 2026-12-22 (C5x and R1C1x are refused though they are no whole cells).
// That 256 characters are too many, and 255 not, is its documentation's.
func TestCheckName(t *testing.T) {
	accepted := []string{"Tax_Rate", "XFE1", `\x`, `a\b`, "a€b", "R1048577C1", "R0", `\1`, "a.b", "a?", "é1", "LET",
		"A1.b", "_", "a1048577", "AAAA1", "_x", "日本", "SUM", "r1048577", `\`, strings.Repeat("a", 255)}
	for _, n := range accepted {
		if err := CheckName(n); err != nil {
			t.Errorf("Excel takes %.20q: %v", n, err)
		}
	}
	refused := []string{"R", "r", "c", "C", "a b", "TRUE", "FALSE", "R2", "R1C", "a:b", "A1", "ABC123", "C5x", ".a",
		"R1C1x", "a/b", "R1C1", "XFD1048576", "1abc", "a-b", "RC", "?a", "C16385", "", "true", "rc", strings.Repeat("a", 256)}
	for _, n := range refused {
		err := CheckName(n)
		if err == nil {
			t.Errorf("Excel refuses %.20q", n)
			continue
		}
		if _, s, ok := strings.Cut(err.Error(), "; "); ok {
			if s = strings.TrimSuffix(s, " would do"); CheckName(s) != nil {
				t.Errorf("%.20q: suggests %q, which Excel refuses too", n, s)
			}
		}
	}
	for n, want := range map[string]string{"ABC123": "ABC_123", "Tax Rate": "Tax_Rate", "1abc": "_1abc", "a-b": "a_b", "R1C1": "R_1C1"} {
		if err := CheckName(n); err == nil || !strings.Contains(err.Error(), "; "+want+" would do") {
			t.Errorf("%q: want %q suggested, got %v", n, want, err)
		}
	}
}

func TestRenameName(t *testing.T) {
	all := func(string) bool { return true }
	book := func(s string) bool { return !strings.EqualFold(s, "Own") } // Own has a Tax of its own
	own := func(s string) bool { return strings.EqualFold(s, "Own") }
	for _, c := range []struct {
		home, in, want string
		mine           NameIn
	}{
		{"S", "Tax*2", "VAT*2", all},
		{"S", "tax+TAX/Tax", "VAT+VAT/VAT", all},
		{"S", "SUM(Tax,Taxes,My.Tax,Tax_1,Tax?)", "SUM(VAT,Taxes,My.Tax,Tax_1,Tax?)", all},
		{"S", `Tax&"Tax ""Tax"""`, `VAT&"Tax ""Tax"""`, all},
		{"S", "Tax!A1+'Tax'!B2+'My Tax'!C3+Tax", "Tax!A1+'Tax'!B2+'My Tax'!C3+VAT", all},
		{"S", "Orders[Tax]+Orders[[#This Row],[Tax]]+Tax[Tax]", "Orders[Tax]+Orders[[#This Row],[Tax]]+Tax[Tax]", all},
		{"S", "Orders['[Tax']]+Tax", "Orders['[Tax']]+VAT", all},
		{"S", "_xlfn.LET(_xlpm.Tax,2,_xlpm.Tax*3)+Tax", "_xlfn.LET(_xlpm.Tax,2,_xlpm.Tax*3)+VAT", all},
		{"S", "LET(Tax,Tax*2,Tax)", "LET(Tax,VAT*2,Tax)", all}, // its own value is read outside it
		{"S", "LAMBDA(Tax,Tax*2)(Tax)", "LAMBDA(Tax,Tax*2)(VAT)", all},
		{"S", "SUM(TAX:TAY)", "SUM(TAX:TAY)", all},
		{"S", "SUM(Tax:B2)", "SUM(VAT:B2)", all},
		{"S", "[0]!Tax+[1]!Tax+[1]S!Tax+'[1]S'!Tax", "[0]!VAT+[1]!Tax+[1]S!Tax+'[1]S'!Tax", all},
		{"S", "#REF!Tax+#REF!", "#REF!Tax+#REF!", all},
		{"S", "1-Tax%", "1-VAT%", all},
		{"S", "Tax+Own!Tax+S!Tax+'Own'!Tax", "VAT+Own!Tax+S!VAT+'Own'!Tax", book},
		{"Own", "Tax+S!Tax", "Tax+S!VAT", book},
		{"S", "Tax+Own!Tax", "Tax+Own!VAT", own},
		{"Own", "Tax+S!Tax", "VAT+S!Tax", own},
	} {
		if got := RenameName(c.in, c.home, "Tax", "VAT", c.mine); got != c.want {
			t.Errorf("on %s, %s\n got %s\nwant %s", c.home, c.in, got, c.want)
		}
		if used := UsesName(c.in, c.home, "Tax", c.mine); used != (c.in != c.want) {
			t.Errorf("on %s, %s: used %v", c.home, c.in, used)
		}
	}
	for _, c := range [][4]string{
		{"RATE(1,2,3)+Rate", "Rate", "Pct", "RATE(1,2,3)+Pct"}, // the function stays
		{"Twice(3)+Twice", "Twice", "Double", "Double(3)+Double"},
		{`\A1+a?*a`, "a?", "b", `\A1+b*a`},
		{"日本*2", "日本", "Japan", "Japan*2"},
	} {
		if got := RenameName(c[0], "S", c[1], c[2], all); got != c[3] {
			t.Errorf("%s: got %s, want %s", c[0], got, c[3])
		}
	}
}

func TestRenameClash(t *testing.T) {
	all := func(string) bool { return true }
	if RenameClash("LET(x,2,x*Tax)", "S", "Tax", "x", all) == "" {
		t.Error("a LET parameter would capture the name")
	}
	if RenameClash("Twice(2)", "S", "Twice", "SUM", all) == "" {
		t.Error("a function would take the call")
	}
	// Two names around a : that would read as columns.
	for _, c := range []struct {
		f, from, to string
		bad         bool
	}{
		{"SUM(Start:Def)", "Start", "Abc", true},
		{"SUM(Def:Start)", "Start", "Abc", true},
		{"SUM(Start:Start)", "Start", "Abc", true},
		{"SUM(Start:Finish)", "Start", "Abc", false},
		{"SUM(Start:B7)", "Start", "Abc", false},
		{"SUM(Start:Def)", "Start", "Begin", false},
		{"SUM(Start,Def)", "Start", "Abc", false},
	} {
		if why := RenameClash(c.f, "S", c.from, c.to, all); (why != "") != c.bad {
			t.Errorf("%s: %s to %s: %q", c.f, c.from, c.to, why)
		}
	}
	// The first sheet of a range over sheets is no name.
	for _, f := range []string{"SUM(Low:Q2!A1)", "SUM(Low:'Q 2'!A1)"} {
		if got := RenameName(f, "S", "Low", "High", all); got != f {
			t.Errorf("%s became %s", f, got)
		}
	}
	if why := RenameClash("LET(x,Tax,x)+Tax", "S", "Tax", "x", all); why != "" {
		t.Errorf("the name is only used outside the parameter: %s", why)
	}
}

// A word with \ or ? is a name, not the cell it holds.
func TestNamesNotCells(t *testing.T) {
	for _, f := range []string{`\A1*2`, "A1?*2"} {
		if refs := Unfixed(f); len(refs) > 0 {
			t.Errorf("%s: read as cells %v", f, refs)
		}
	}
}

func TestUnknown(t *testing.T) {
	ts := []Table{{Name: "Sales", Columns: []string{"Units", "Unit Price", "A#"}}, {Name: "Rates", Columns: []string{"Tax"}}}
	for f, want := range map[string][2]string{
		"[@Units]*[@[Unit Price]]":          {},
		"SUM(Sales[units])+SUM(Rates[Tax])": {},
		"Sales[[#Totals],[Units]]*[@[A'#]]": {},
		"SUM(Sales[[Units]:[Unit Price]])":  {},
		"SUM(Sales[#Data])+ROWS(Sales[])":   {},
		"\"[@Nope]\"&[@Units]":              {},
		"[1]Sheet1!A1+[@Units]":             {},
		"[@Nope]*2":                         {"Sales", "Nope"},
		"SUM(Sales[[Units]:[Gone]])":        {"Sales", "Gone"},
		"SUM(Rates[Units])":                 {"Rates", "Units"},
		"SUM(Lost[Units])":                  {"Lost", ""},
	} {
		if a, b := Unknown(f, "Sales", ts); a != want[0] || b != want[1] {
			t.Errorf("%s: %q %q, want %q", f, a, b, want)
		}
	}
}

func TestUnqualifiedNames(t *testing.T) {
	local := map[string]string{"PRICE": "Price", "TAX": "Tax", "SUM": "Sum", "増分": "増分", "TWICE": "Twice"}
	for f, want := range map[string]string{
		"price+PRICE+増分+twice(2)":                     "Price,増分,Twice",
		"LET(Tax,Tax+1,Tax)+LAMBDA(Price,Price)(3)":   "Tax",
		"SUM(TAX:TAY)+SUM(Price[Tax])+LEN(\"Price\")": "",
		"Tax!A1+'Tax'!Price+[0]!Tax+[1]Data!Price":    "",
		`INDIRECT("price")+INDIRECT("$A$2")`:          "Price",
		"SUM(Tax!Tax,Tax,Price#)":                     "Tax,Price",
		"_xlfn.LET(_xlpm.Tax,1,_xlpm.Tax)+SUM+Price":  "Sum,Price",
	} {
		names, dynamic := UnqualifiedNames(f, local)
		if got := strings.Join(names, ","); got != want || dynamic {
			t.Errorf("%s: got %q, want %q", f, got, want)
		}
	}
}
