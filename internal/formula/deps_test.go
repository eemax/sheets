package formula

import (
	"reflect"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

func TestDepsOf(t *testing.T) {
	for _, tt := range []struct {
		f                  string
		refs               []string // as Sheet!Range, own sheet as !Range
		names, tables      []string
		volatile, position bool
		external           bool
	}{
		{f: "SUM(B2:B9)*Rate", refs: []string{"!B2:B9"}, names: []string{"Rate"}},
		{f: "Data!$A$1+'My Sheet'!C3:D4", refs: []string{"Data!A1", "My Sheet!C3:D4"}},
		{f: "SUM(A:A)+SUM(3:4)", refs: []string{"!A1:A1048576", "!A3:XFD4"}},
		{f: "SUM(Sales[Units])+[@Price]", tables: []string{"Sales", ""}},
		{f: `IF(A1>0,"Rate",NOW())`, refs: []string{"!A1"}, volatile: true},
		{f: "INDIRECT(\"B\"&ROW())", volatile: true, position: true},
		{f: "OFFSET(A1,1,1)", refs: []string{"!A1"}, volatile: true},
		{f: "LET(x,B2,y,C2,x*y+Tax)", refs: []string{"!B2", "!C2"}, names: []string{"Tax"}},
		{f: "_xlfn.LET(_xlpm.x,B2,_xlpm.x*2)", refs: []string{"!B2"}},
		{f: "LET(Tax,2,Tax*3)+Tax", names: []string{"Tax"}}, // the workbook's again after it
		{f: "Double(B2)", refs: []string{"!B2"}, names: []string{"Double"}},
		{f: "[1]Rates!B2*2", external: true},
		{f: "'[Book.xlsx]Rates'!B2+A1", refs: []string{"!A1"}, external: true},
		{f: "[1]Rates!$B$2:$B$9*Rate", names: []string{"Rate"}, external: true},
		{f: "[1]Rates!Euro+[1]!Euro", external: true}, // names of the other workbook
		{f: "SUM([1]!Sales[Units],[1]!Sales[[#This Row],[Units]],Sales[Price])", tables: []string{"Sales"}, external: true},
		{f: "SUM(Jan:Dec!B2)+C1", refs: []string{"!C1"}}, // see TestSpans
		{f: "IF(A1,#N/A,#DIV/0!)&#NAME?", refs: []string{"!A1"}},
		{f: "TRUE+1.5E+3+FALSE", refs: nil},
		{f: "IF(ISERROR(A1),#N/A,#REF!)", refs: []string{"!A1"}},
		{f: "COLUMNS(A1:C1)", refs: []string{"!A1:C1"}, position: true},
		{f: "Sheet2!Total*2", names: []string{"Total"}},
	} {
		d := DepsOf(tt.f)
		var refs []string
		for _, r := range d.Refs {
			refs = append(refs, r.Sheet+"!"+r.Range.String())
		}
		if !reflect.DeepEqual(refs, tt.refs) || !reflect.DeepEqual(d.Names, tt.names) || !reflect.DeepEqual(d.Tables, tt.tables) ||
			d.Volatile != tt.volatile || d.Position != tt.position || d.External != tt.external {
			t.Errorf("DepsOf(%q) = refs %v names %v tables %q volatile %v position %v external %v", tt.f, refs, d.Names, d.Tables, d.Volatile, d.Position, d.External)
		}
	}
}

func TestErrorLiterals(t *testing.T) {
	for f, want := range map[string][]string{
		"SUM(#REF!)+#N/A":         {"#REF!", "#N/A"},
		`IF(A1="#N/A",1,#DIV/0!)`: {"#DIV/0!"},
		"Data!#REF!*2":            {"#REF!"},
		"SUM(A1:A3)":              nil,
	} {
		if got := ErrorLiterals(f); !reflect.DeepEqual(got, want) {
			t.Errorf("ErrorLiterals(%q) = %q, want %q", f, got, want)
		}
	}
}

func TestSpans(t *testing.T) {
	for f, want := range map[string]string{
		"SUM(Jan:Mar!B2,A1)":                    "Jan..Mar B2",
		"SUM('Jan 1:Mar 2'!$A$1:B2)":            "Jan 1..Mar 2 A1:B2",
		"SUM(Jan:'O''Neil'!A:A)":                "Jan..O'Neil A1:A1048576",
		"SUM([0]Jan:Mar!A1)":                    "Jan..Mar A1",
		"SUM(Jan:Feb!A1:A2)+MAX(Feb:Mar!C3)":    "Jan..Feb A1:A2 Feb..Mar C3",
		"SUM([1]Jan:Mar!A1)":                    "outside",
		"SUM('[1]Jan 1:Mar'!A1)":                "outside",
		"SUM([1]!Sales[Units])+SUM(S:Rates!A9)": "outside S..Rates A9",
		"SUM(Jan:Mar!Tax)":                      ".. " + grid.Range{}.String(),
		"SUM(A1:Data!B2)":                       "A1..Data B2",
		"SUM(Data!A1:B2)":                       "",
		`IF(A1="x:y!z",Data!B1:B2,Data!C1)`:     "",
		"'My Sheet'!A1:B2":                      "",
	} {
		d := DepsOf(f)
		var got []string
		if d.External {
			got = append(got, "outside")
		}
		for _, s := range d.Spans {
			got = append(got, s.First+".."+s.Last+" "+s.Range.String())
		}
		if s := strings.Join(got, " "); s != want || d.Multi != (len(d.Spans) > 0) {
			t.Errorf("%s: %q (several %v), want %q", f, s, d.Multi, want)
		}
	}
}
