package xlsx

import "testing"

// A space between two references is an operator: SUM(Nums D!A2:A3) sums what
// the two share, where dropping it made a name NumsD of them, and 0.
func TestAggregateOfCrossing(t *testing.T) {
	for text, want := range map[string]bool{
		"SUM(Nums D!A2:A3)":        false,
		"SUM(A1:A3 A2:B2)":         false,
		"SUM(Nums 'My sheet'!A2)":  false,
		"SUM( A1:A3 , B1:B2 )":     true,
		"SUM('My sheet'!A1:A3)":    true,
		"SUM(D! A1:A3)":            true,
		"SUM (A1 : A3)":            true,
		"SUM(A1:A3)":               true,
		"SUM('My sheet'!A1:A3 A2)": false,
	} {
		if _, _, ok := aggregateOf(text); ok != want {
			t.Errorf("%s: taken as a plain sum of ranges: %v, want %v", text, ok, want)
		}
	}
}
