package engine

import (
	"strings"
	"testing"
)

func TestLanguageOrder(t *testing.T) {
	// The recorded orders still give the recorded answers (plain.txt,
	// operators.txt). It's choosing them over another alphabet that's unsafe.
	for _, pair := range [][2]string{{"Åre", "Zug"}, {"Ä", "Z"}, {"Öl", "Zebra"}, {"å", "b"}} {
		for _, system := range []textSystem{macSystem, windowsSystem, swedishSystem} {
			o := textOrder{system: system}
			r, sure := o.compareText(pair[0], pair[1])
			if sure != certain || (r < 0) != (system != swedishSystem) {
				t.Errorf("order %d of %q: got %d (%d)", system, pair, r, sure)
			}
		}
	}
	e := New(newBook(map[string]any{
		"A1": "Adam", "A2": "Bo", "A3": "Zed", "A4": "Åsa", "A5": "Örjan",
		"B1": 1, "B2": 2, "B3": 3, "B4": 4, "B5": 5,
	}))
	for _, f := range []string{
		`IF("Å"<"Z","before","after")`, `"ä">"Z"`, `"ö"<= "Z"`, `"Ø">="Z"`,
		`"Æble"<"Z"`, `"A"&UNICHAR(778)<"Z"`, `"SÖ"<"Sz"`, `"Åb"<"Az"`,
		`VLOOKUP("Åsa",A1:B5,2,TRUE)`, `MATCH("Åsa",A1:A5,1)`, `LOOKUP("Åsa",A1:A5,B1:B5)`,
		`XMATCH("B",A1:A5,-1)`, `XLOOKUP("Zz",A1:A5,B1:B5,,1)`,
		`HLOOKUP("Åsa",{"Adam","Bo","Zed","Åsa","Örjan";1,2,3,4,5},2)`,
		`TEXTJOIN(",",TRUE,SORT(A1:A5))`, `COUNTIF(A1:A5,">Z")`,
	} {
		if got := e.Eval("Sheet1", 1, 3, f); got.Str != ErrUnsupported || !strings.Contains(got.Why(), "language") {
			t.Errorf("%s: %s, want unknown because of language", f, told(got))
		}
	}
	for f, want := range map[string]Value{
		`"Å"="å"`: boolean(true), `"Ä"<>"a"`: boolean(true), `"Ä"="Z"`: boolean(false),
		`"Å"<"Åke"`: boolean(true), `"Bö"<"Cå"`: boolean(true), `"Åre"<"Åsa"`: boolean(true),
		`"Åz"<"Ab"`: boolean(false), `"é"<"f"`: boolean(true),
		`VLOOKUP("åsa",A1:B5,2,FALSE)`: num(4), `MATCH("åsa",A1:A5,0)`: num(4),
		`XMATCH("Åsa",A1:A5,-1)`: num(4), `XLOOKUP("Åsa",A1:A5,B1:B5)`: num(4),
		`XMATCH("Åse",A1:A5,-1)`: num(4), `XLOOKUP("Ö",A1:A5,B1:B5,,1)`: num(5),
		`IF("Å"<"Z",1,1)`: num(1),
	} {
		if got := e.Eval("Sheet1", 1, 3, f); !sameValue(got, want) {
			t.Errorf("%s: %s, want %s", f, told(got), told(want))
		}
	}
}
