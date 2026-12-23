package formula

import "testing"

func TestDropTables(t *testing.T) {
	for f, want := range map[string]string{
		"SUM(Sales[Net])": "SUM(#REF!)",
		"SUM(sales[[#All],[Net]:[Tax]])+Sales2[Net]":              "SUM(#REF!)+Sales2[Net]",
		"ROWS(Sales)+COLUMNS(Cost[#Headers])":                     "ROWS(#REF!)+COLUMNS(#REF!)",
		`"Sales[Net]"&LEN("Sales")`:                               `"Sales[Net]"&LEN("Sales")`,
		"LET(Sales,2,Sales*3)":                                    "LET(Sales,2,Sales*3)",
		"LET(x,Sales[Net],SUM(x))":                                "LET(x,#REF!,SUM(x))",
		"SUM([1]!Sales[Net])":                                     "SUM([1]!Sales[Net])",
		"Sales!A1+SUM('Sales'!B2:B4)":                             "Sales!A1+SUM('Sales'!B2:B4)",
		"[@Net]*2":                                                "[@Net]*2",
		"SUMIFS(Sales[Net],Sales[Item],Cost[[#This Row],[Item]])": "SUMIFS(#REF!,#REF!,#REF!)",
	} {
		if got := DropTables(f, []string{"Sales", "Cost"}); got != want {
			t.Errorf("%s: %s, want %s", f, got, want)
		}
	}
}
