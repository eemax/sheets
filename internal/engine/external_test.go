package engine

import (
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/grid"
)

// linkedBook keeps values of workbook 1: sheets "BA", "May 2021" and "Bare"
// (nothing kept), as cells "BA!A1".
type linkedBook struct {
	*mapBook
	kept map[string]Value
}

func (b *linkedBook) ExternalCell(book int, sheet string, row, col int) (Value, bool) {
	v, ok := b.kept[sheet+"!"+grid.CellName(row, col)]
	return v, ok && book == 1
}

func (b *linkedBook) ExternalExtent(book int, sheet string) (rows, cols int, ok bool) {
	for k := range b.kept {
		if s, cell, _ := strings.Cut(k, "!"); s == sheet {
			r, c, _ := grid.ParseCell(cell)
			rows, cols = max(rows, r), max(cols, c)
		}
	}
	return rows, cols, book == 1 && (rows > 0 || sheet == "Bare")
}

func TestExternal(t *testing.T) {
	b := &linkedBook{newBook(map[string]any{"A1": "pear", "A2": "plum", "A3": 2, "Data!A1": 99, "D1": "=[1]BA!A1"}), newBook(map[string]any{
		"BA!A1": "apple", "BA!A2": "pear", "BA!A3": "fig",
		"BA!B1": 10, "BA!B2": 20, "BA!B3": 30, "BA!C1": "#N/A", "BA!C2": true,
		"BA!E1": 1, "BA!E2": 2, "BA!E4": 4, // E3 is not kept
		"May 2021!A1": 7,
	}).cells}
	b.kept["BA!F1"] = Value{} // kept, and blank
	b.names["RATES"] = "[1]BA!$B$1:$B$3"
	b.names["THEIRS"] = "[1]!Rates"
	for f, want := range map[string]string{
		"[1]BA!$A$1":                    `"apple"`,
		"+[1]BA!B2*A3":                  "40",
		"'[1]BA'!B1+'[1]May 2021'!$A$1": "17",
		"[1]BA!C1":                      "#N/A",
		"[1]BA!C2":                      "TRUE",
		"[1]BA!F1":                      "0",
		"[1]BA!F1&\"x\"":                `"x"`,
		"D1&\"s\"":                      `"apples"`,
		"SUM([1]BA!B1:B3)":              "60",
		"SUM([1]BA!$B$1:$B$2,A3)":       "32",
		"SUM(Rates)":                    "60",
		"SUMPRODUCT(([1]BA!A1:A3=A1)*[1]BA!B1:B3)":     "20",
		"INDEX([1]BA!$B$1:$B$9,MATCH(A1,[1]BA!A:A,0))": "20",
		"VLOOKUP(A1,[1]BA!A:B,2,FALSE)":                "20",
		"VLOOKUP(\"P*\",[1]BA!A:B,2,0)":                "20",
		"VLOOKUP(A1,[1]BA!A:B,3,FALSE)":                "#REF!",
		"HLOOKUP(10,[1]BA!B1:B3,3,FALSE)":              "30",
		"XLOOKUP(A1,[1]BA!A:A,[1]BA!B:B)":              "20",
		"XMATCH(A1,[1]BA!A1:A9)":                       "2",
		"MATCH(2,[1]BA!E1:E9,0)":                       "2",
		"MATCH(A1,[1]BA!A1:B3,0)":                      "#N/A",
		"MATCH(A2,[1]BA!A1:A3,0)":                      "#N/A",
		"[1]BA!#REF!":                                  "#REF!",
		"IF(TRUE,1,[1]BA!Z9)":                          "1",
		"ROWS([1]BA!E1:E9)":                            "9",

		// Not kept: unknown, not blank, whatever wraps it.
		"[1]BA!E3":                           "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"IFERROR([1]BA!E3,0)":                "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"SUM([1]BA!E1:E4)":                   "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"SUM([1]BA!B:B)":                     "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"SUM([1]BA!B50:B1048576)":            "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"VLOOKUP(A2,[1]BA!A:B,2,FALSE)":      "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"IFERROR(MATCH(4,[1]BA!E:E,0),\"\")": "unknown: it reads cells of BA in another workbook that the file keeps no values of",
		"[1]Bare!A1":                         "unknown: it reads cells of Bare in another workbook that the file keeps no values of",
		"[1]Other!A1":                        "unknown: it reads Other in another workbook, of which the file keeps nothing",
		"[2]BA!A1":                           "unknown: it reads BA in another workbook, of which the file keeps nothing",
		"[1]BA!Rates":                        "unknown: uses a name of another workbook",
		"[1]!Rates":                          "unknown: uses a name of another workbook",
		"Theirs*2":                           "unknown: the name Theirs uses a name of another workbook",
		"'[Book.xlsx]BA'!A1":                 "unknown: links to another workbook",
		"[0]!Rates":                          "unknown: links to another workbook",

		// What Excel does not do with a closed workbook.
		"COUNTIF([1]BA!A1:A3,A1)":          "unknown: COUNTIF is given cells of another workbook, which Excel reads only while that workbook is open",
		"SUMIFS(Rates,[1]BA!A1:A3,A1)":     "unknown: SUMIFS is given cells of another workbook, which Excel reads only while that workbook is open",
		"SUM(OFFSET([1]BA!B1,1,0))":        "unknown: OFFSET is given cells of another workbook, which Excel reads only while that workbook is open",
		"SUM([1]BA!B1:[1]BA!B2)":           "unknown: it joins references into another workbook",
		"INDIRECT(\"[1]BA!A1\")":           "#REF!",
		"INDIRECT(\"'[Book.xlsx]BA'!A1\")": "#REF!",

		// A table of a closed workbook is #REF! once recalculated.
		"[1]!Sales[[#This Row],[Date]]":       "#REF!",
		"SUM([1]!Sales[Units])":               "#REF!",
		"IFERROR(SUM([1]!Sales[Units]),A3)":   "2",
		"SUM([1]!Sales[It''s '] here],B1)":    "#REF!",
		"\"<=\"&[1]!Sales[[#This Row],[D]]-1": "#REF!",
		"AVERAGEIFS([1]!T1[Beans],[1]!T1[Date],\"<=\"&[1]!T1[[#This Row],[Date]],[1]!T1[Date],\">=\"&[1]!T1[[#This Row],[Date]]-365)": "#REF!",
	} {
		if got := show(New(b).Eval("Sheet1", 1, 26, f)); got != want {
			t.Errorf("=%s: got %s, want %s", f, got, want)
		}
	}
	// A book that keeps nothing.
	if got := show(New(b.mapBook).Eval("Sheet1", 1, 26, "[1]BA!A1")); got != "unknown: links to another workbook" {
		t.Error(got)
	}
	// What a formula reads of its own workbook is not told from one that
	// reads another's.
	if _, ok := Reference("[1]BA!A1"); ok {
		t.Error("a cell of another workbook taken for one of this")
	}
	if _, err := Calls("SUM([1]BA!A1:A3,B1)"); err == nil {
		t.Error("the calls of a formula that reads another workbook")
	}
}
