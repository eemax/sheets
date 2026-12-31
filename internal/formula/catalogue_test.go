package formula

import (
	"slices"
	"strings"
	"testing"
)

// [MS-XLSX] Functions distinguishes four additions without a prefix from
// future and worksheet-only calls. [MS-XLSB] Ftab supplies the regional
// names omitted from the English alphabetical list.
func TestExcelCatalogue(t *testing.T) {
	for prefix, names := range map[string]string{
		"": `DATESTRING NUMBERSTRING USDOLLAR ISTHAIDIGIT ROUNDBAHTDOWN ROUNDBAHTUP
			THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING THAISTRINGLENGTH THAIYEAR
			ECMA.CEILING ISO.CEILING NETWORKDAYS.INTL WORKDAY.INTL`,
		"_xlfn.": `COPILOT DETECTLANGUAGE ENCODEURL ENTITY FORMATNUMBER LONGTEXT PQSOURCE
			PYTHON_STR PYTHON_TYPE PYTHON_TYPENAME STOCKHISTORY TRANSLATE FORECAST.LINEAR`,
		"_xlfn._xlws.": "FILTER PY SORT",
	} {
		for _, fn := range strings.Fields(names) {
			call := fn + "(A1)"
			stored := prefix + call
			if !IsFunction(strings.ToLower(prefix+fn)) || len(UnknownFunctions(call, nil)) != 0 {
				t.Errorf("%s is a worksheet function", fn)
			}
			if ToFile(call) != stored || ToFile(stored) != stored || FromFile(stored) != call {
				t.Errorf("%s: stored as %s, want %s (read back as %s)", call, ToFile(call), stored, FromFile(stored))
			}
			if got := Unprefixed(strings.ToLower(call)); (prefix == "" && len(got) != 0) ||
				(prefix != "" && !slices.Equal(got, []string{fn})) || len(Unprefixed(stored)) != 0 {
				t.Errorf("%s: wrong missing prefix report %v", call, got)
			}
		}
	}
	if got := UnknownFunctions(`ENCODEURL(A1)&ENCODEUR(A1)&"STOCKHISTORY()"`, nil); !slices.Equal(got, []string{"ENCODEUR"}) {
		t.Errorf("unknown functions: %v", got)
	}
	if got := Unprefixed(`_xlfn.PY(0,1)+_XLWS.SORT(A1:A2)+_xlpm.PY(1)+_XLFN._XLWS.FILTER(A1:A2,1)`); !slices.Equal(got, []string{"PY", "SORT"}) {
		t.Errorf("incomplete worksheet prefixes: %v", got)
	}
}
